Imports System.Data.SqlClient
Imports Azure
Imports Azure.Storage.Files.Shares
Imports System.Diagnostics.Eventing.Reader
Imports IO = System.IO
Imports iText.Kernel.Pdf
Imports iText.Kernel.Utils
Public Class DetalleValidacion
    Inherits System.Web.UI.Page
#Region "Propiedades Forma"
    Dim cls As New clsDatos
    Dim sql As String
    Dim ds As DataSet
    Dim dsDos As DataSet
    Dim database As String = ConfigurationManager.ConnectionStrings("database").ConnectionString
    Dim connectionString As String = ConfigurationManager.ConnectionStrings("sqlstr").ConnectionString
    Private connectionStringAzure As String = ConfigurationManager.ConnectionStrings("azureFile").ConnectionString
    Private shareName As String = "soportes"

#End Region
    Protected Sub Page_Load(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.Load
        Try
            inicializarAdvertencia()
            inicializarError()
            inicializarExito()
            If Not IsPostBack Then
                Me.hdfNit.Value = Session("nit")
                Me.hdfNumeroIdenti.Value = Session("identificacion")
                Me.hdfFecIni.Value = Session("fecInicio")
                Me.hdfFecFin.Value = Session("fecFinal")
                Me.hdfId.Value = Session("ID")
                Me.hdfNitSesion.Value = Session("nit")
                Me.hdfNumRadicado.Value = Me.txtNumRadicado.Text
                CargarTIPOSPAG()
                CargarTIPOSaTENCION()
                CargarCONTINGENCIAS()
                CargarTIPOSORIGEN()
                CargarEmpresas()
                Dim numRadicado As String = Session("numRadicado")
                Dim nit As String = Session("nit")
                Dim identificacion As String = Session("identificacion")
                Dim fecInicio As String = Session("fecInicio")
                Dim fecFinal As String = Session("fecFinal")

                If numRadicado <> "" And nit <> "" And identificacion <> "" And fecInicio <> "" And fecFinal <> "" Then
                    cargardetalle()
                End If
                CargarContabilidad()
            End If

        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub
#Region "Acciones objetos"
    Private Function MergePdfs(firstPdf As Byte(), secondPdf As Byte()) As Byte()
        Using outputMs As New IO.MemoryStream()
            Using pdfWriter As New PdfWriter(outputMs)
                pdfWriter.SetCloseStream(False)
                Using pdfDocSalida As New PdfDocument(pdfWriter)
                    Dim merger As New PdfMerger(pdfDocSalida)

                    ' Fusionar primer PDF
                    Using msIn1 As New IO.MemoryStream(firstPdf)
                        Using reader1 As New PdfReader(msIn1)
                            Using pdfDoc1 As New PdfDocument(reader1)
                                merger.Merge(pdfDoc1, 1, pdfDoc1.GetNumberOfPages())
                            End Using
                        End Using
                    End Using

                    ' Fusionar segundo PDF
                    Using msIn2 As New IO.MemoryStream(secondPdf)
                        Using reader2 As New PdfReader(msIn2)
                            Using pdfDoc2 As New PdfDocument(reader2)
                                merger.Merge(pdfDoc2, 1, pdfDoc2.GetNumberOfPages())
                            End Using
                        End Using
                    End Using
                End Using
            End Using
            Return outputMs.ToArray()
        End Using
    End Function
    Protected Sub btnSubirPDF_Click(sender As Object, e As EventArgs)
        divUploadControls.Visible = True
    End Sub
    Protected Sub btnConfirmarSubida_Click(sender As Object, e As EventArgs)
        Try
            If fuPDF.HasFile Then
                Dim extension As String = System.IO.Path.GetExtension(fuPDF.FileName).ToLower()
                If extension = ".pdf" Then
                    Dim nit As String = Me.hdfNit.Value
                    Dim numIdentificacion As String = Me.txtNumIdentificacion.Text
                    Dim numRadicado As String = Me.txtNumRadicado.Text & ".pdf"
                    Dim shareClient As New ShareClient(connectionStringAzure, shareName)
                    Dim directoryClient As ShareDirectoryClient = shareClient.GetDirectoryClient(nit & "/" & numIdentificacion)
                    directoryClient.CreateIfNotExists()
                    Dim fileClient As ShareFileClient = directoryClient.GetFileClient(numRadicado)

                    Dim newPdfBytes As Byte()
                    Using ms As New IO.MemoryStream()
                        fuPDF.PostedFile.InputStream.CopyTo(ms)
                        newPdfBytes = ms.ToArray()
                    End Using
                    Dim finalPdfBytes As Byte()
                    Dim fileExists As Boolean = False
                    Try
                        Dim props = fileClient.GetProperties()
                        fileExists = props.Value.ContentLength > 0
                    Catch
                        fileExists = False
                    End Try

                    If fileExists Then
                        Dim existingPdfBytes As Byte()
                        Using ms As New IO.MemoryStream()
                            fileClient.Download().Value.Content.CopyTo(ms)
                            existingPdfBytes = ms.ToArray()
                        End Using
                        If rblPosicion.SelectedValue = "primero" Then
                            finalPdfBytes = MergePdfs(newPdfBytes, existingPdfBytes)
                        Else
                            finalPdfBytes = MergePdfs(existingPdfBytes, newPdfBytes)
                        End If
                    Else
                        finalPdfBytes = newPdfBytes
                    End If
                    fileClient.Create(finalPdfBytes.Length)
                    Dim bufferSize As Integer = 4 * 1024 * 1024
                    Dim position As Long = 0
                    Using inputStream As New IO.MemoryStream(finalPdfBytes)
                        Dim buffer(bufferSize - 1) As Byte
                        Dim bytesRead As Integer
                        Do
                            bytesRead = inputStream.Read(buffer, 0, bufferSize)
                            If bytesRead > 0 Then
                                Using chunk As New IO.MemoryStream(buffer, 0, bytesRead)
                                    fileClient.UploadRange(New HttpRange(position, bytesRead), chunk)
                                End Using
                                position += bytesRead
                            End If
                        Loop While bytesRead > 0
                    End Using
                    ScriptManager.RegisterStartupScript(Me, Me.GetType(), "alert",
                    "alert('El archivo PDF se ha combinado y subido correctamente a Azure Files.');", True)
                    fuPDF.Visible = False
                    btnConfirmarSubida.Visible = False
                    btnSubirPDF.Visible = False
                    rblPosicion.Visible = False
                Else
                    ScriptManager.RegisterStartupScript(Me, Me.GetType(), "alert",
                    "alert('Por favor seleccione un archivo PDF.');", True)
                End If
            Else
                ScriptManager.RegisterStartupScript(Me, Me.GetType(), "alert",
                "alert('Por favor seleccione un archivo para subir.');", True)
            End If
        Catch ex As Exception
            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "alert",
            "alert('Error al subir el PDF: " & ex.Message.Replace("'", "\'") & "');", True)
        End Try
    End Sub
    Protected Sub btnRegistrar_Click(ByVal sender As Object, ByVal e As EventArgs) Handles btnRegistrar.Click
        Try
            Dim Id As String = Session("ID")
            Dim observacion As String = Me.ObservacionHidden.Value.Trim().Replace("'", "''")
            Dim numrad = Session("numRadicado")
            Dim CAUDEV As String
            If String.IsNullOrWhiteSpace(observacion) Then
                reportarError("Debe seleccionar una observación válida.")
                Exit Sub
            End If
            Dim valorErrorCarga As String = If(observacion.ToUpper().Contains("REPETIDA"), observacion, "Ok")
            sql = "UPDATE " & database & "..PAGOS_RESULTADO_CARGA SET " &
              " ESTADO_CARGA = '" & valorErrorCarga & "' " &
              " WHERE id = '" & Id & "' "
            cls.Ejecutar(sql)
            Dim numRadicado As String = Me.txtNumRadicado.Text.Trim()
            Dim numeroIdentificacion As String = Me.hdfNumeroIdenti.Value.Trim()
            sql = $"SELECT CAUPAG  FROM {database}..TIPOSPAG WHERE DESCRIPCION_CAUPAG = '{observacion}'"
            Dim dsDos As DataSet = cls.CrearDS(sql)
            If dsDos.Tables(0).Rows.Count > 0 Then
                CAUDEV = dsDos.Tables(0).Rows(0)("CAUPAG").ToString()
            End If
            Dim sqlUpdate As String = $"UPDATE {database}..RTAEPS " &
                                      $"SET CAUDEV = '{CAUDEV}' " &
                                      $"WHERE NUMRAD = '{numrad}'"
            cls.Ejecutar(sqlUpdate)
            Dim logSql As String = "INSERT INTO logs (log_message, Fecha, Nivel, USUARIO, PROCESO) " &
                               "VALUES ('Actualización - SECUENCIAL_INCAPACIDAD: " & Me.hdfSecuancial.Value & "', " &
                               "(SYSDATETIMEOFFSET() AT TIME ZONE 'UTC' AT TIME ZONE 'SA Pacific Standard Time'), 'INFO', '" & Session("usuario") & "', 'Actualizar Recursos H')"
            cls.Ejecutar(logSql)
            ocultarProcesamientoOk()
            ocultarMensajes()
            reportarExito("Se actualizó correctamente")
            Me.btnRegresar.Visible = True
        Catch ex As Exception
            reportarError("Error al actualizar: " & ex.Message)
        End Try
    End Sub
    Private Sub CargarEmpresas()
        Try
            Using con As New SqlConnection(connectionString)
                Dim sql As String = "SELECT NIT, EMPRESA, NIT + ' - ' + EMPRESA AS EMPRESA_NIT FROM " & database & "..EMPRESAS ORDER BY EMPRESA"
                Dim cmd As New SqlCommand(sql, con)
                con.Open()
                Dim reader As SqlDataReader = cmd.ExecuteReader()
                ddlNit.DataSource = reader
                ddlNit.DataTextField = "EMPRESA_NIT"
                ddlNit.DataValueField = "NIT"
                ddlNit.DataBind()
                reader.Close()
            End Using
            ddlNit.Items.Insert(0, New ListItem("--Seleccionar Empresa--", ""))
        Catch ex As Exception
            reportarError("Error al cargar Empresas: " & ex.Message)
        End Try
    End Sub
    Private Sub CargarTIPOSPAG()
        Try
            Using con As New SqlConnection(connectionString)
                Dim sql As String = "SELECT UPPER(DESCRIPCION_CAUPAG) AS DESCRIPCION_CAUPAG FROM TIPOSPAG ORDER BY DESCRIPCION_CAUPAG"
                Dim cmd As New SqlCommand(sql, con)
                con.Open()
                Dim reader As SqlDataReader = cmd.ExecuteReader()
                ddlTIPOSPAG.DataSource = reader
                ddlTIPOSPAG.DataTextField = "DESCRIPCION_CAUPAG"
                ddlTIPOSPAG.DataValueField = "DESCRIPCION_CAUPAG"
                ddlTIPOSPAG.DataBind()
                reader.Close()
            End Using
            ddlTIPOSPAG.Items.Insert(0, New ListItem("--Seleccionar --", ""))
        Catch ex As Exception
            reportarError("Error al cargar : " & ex.Message)
        End Try
    End Sub
    Private Sub CargarTIPOSaTENCION()
        Try
            Using con As New SqlConnection(connectionString)
                Dim sql As String = "SELECT TIPO_ATENCION,UPPER(DESCRIPCION_TIPO_ATENCION) AS DESCRIPCION_TIPO_ATENCION FROM TIPOS_ATENCION ORDER BY DESCRIPCION_TIPO_ATENCION"
                Dim cmd As New SqlCommand(sql, con)
                con.Open()
                Dim reader As SqlDataReader = cmd.ExecuteReader()
                ddlTipoAte.DataSource = reader
                ddlTipoAte.DataTextField = "DESCRIPCION_TIPO_ATENCION"
                ddlTipoAte.DataValueField = "TIPO_ATENCION"
                ddlTipoAte.DataBind()
                reader.Close()
            End Using
        Catch ex As Exception
            reportarError("Error al cargar : " & ex.Message)
        End Try
    End Sub
    Private Sub CargarCONTINGENCIAS()
        Try
            Using con As New SqlConnection(connectionString)
                Dim sql As String = "SELECT TIPO_CONTINGENCIA,UPPER(DESCRIPCION_TIPO_CONTINGENCIA) AS DESCRIPCION_TIPO_CONTINGENCIA FROM TIPOS_CONTINGENCIAS ORDER BY DESCRIPCION_TIPO_CONTINGENCIA"
                Dim cmd As New SqlCommand(sql, con)
                con.Open()
                Dim reader As SqlDataReader = cmd.ExecuteReader()
                ddlTipoContin.DataSource = reader
                ddlTipoContin.DataTextField = "DESCRIPCION_TIPO_CONTINGENCIA"
                ddlTipoContin.DataValueField = "TIPO_CONTINGENCIA"
                ddlTipoContin.DataBind()
                reader.Close()
            End Using
        Catch ex As Exception
            reportarError("Error al cargar : " & ex.Message)
        End Try
    End Sub
    Private Sub CargarTIPOSORIGEN()
        Try
            Using con As New SqlConnection(connectionString)
                Dim sql As String = "SELECT ORIGEN_ENFERMEDAD,UPPER(DESCRIPCION_ORIGEN_ENFERMEDAD) AS DESCRIPCION_ORIGEN_ENFERMEDAD FROM ORIGEN_ENFERMEDADES ORDER BY DESCRIPCION_ORIGEN_ENFERMEDAD"
                Dim cmd As New SqlCommand(sql, con)
                con.Open()
                Dim reader As SqlDataReader = cmd.ExecuteReader()
                ddlOriEnfermedad.DataSource = reader
                ddlOriEnfermedad.DataTextField = "DESCRIPCION_ORIGEN_ENFERMEDAD"
                ddlOriEnfermedad.DataValueField = "ORIGEN_ENFERMEDAD"
                ddlOriEnfermedad.DataBind()
                reader.Close()
            End Using
        Catch ex As Exception
            reportarError("Error al cargar : " & ex.Message)
        End Try
    End Sub
    Protected Sub btnRegresar_Click(ByVal sender As Object, ByVal e As EventArgs) Handles btnRegresar.Click
        Try
            Response.Redirect("~/ListadoModuloValidacion.aspx", False)
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub
#End Region
#Region "Funciones empleado"
    Private Sub cargardetalle()
        Try
            Dim Id As String = Session("ID")
            Dim NUMRAD = Session("numRadicado")
            Dim fechaInicio As String = ""
            If Not String.IsNullOrEmpty(Me.hdfFecIni.Value) Then
                Dim dtTemp As DateTime
                If DateTime.TryParse(Me.hdfFecIni.Value, dtTemp) Then
                    fechaInicio = dtTemp.ToString("yyyy-MM-dd")
                End If
            End If
            Dim numeroId As String = Me.hdfNumeroIdenti.Value.ToString().Trim()
            Dim Secuancial As String = Me.hdfSecuancial.Value.ToString().Trim()
            Dim idRegistro As String = Me.hdfId.Value.ToString().Trim()
            Dim nit As String = Me.hdfNit.Value.ToString().Trim()
            Dim fechaFin As String = ""
            If Not String.IsNullOrEmpty(Me.hdfFecFin.Value) Then
                Dim dtTemp As DateTime
                If DateTime.TryParse(Me.hdfFecFin.Value, dtTemp) Then
                    fechaFin = dtTemp.ToString("yyyy-MM-dd")
                End If
            End If
            Dim diagnostico As String = Me.hdfDias.Value.ToString().Trim()
            Dim no_radicacion As String
            Dim valapr As String = ""

            ' Consulta para obtener el número de radicado y valor aprobado
            sql = $"SELECT R.NO_RADICACION, T.VALAPR " &
              $"FROM {database}..RADICACIONES R " &
              $"INNER JOIN {database}..RTAEPS T ON T.NUMRAD = R.NUMRAD " &
              $"WHERE R.NUMRAD = '{NUMRAD}'"
            Dim ds As DataSet = cls.CrearDS(sql)
            If ds.Tables(0).Rows.Count > 0 Then
                no_radicacion = ds.Tables(0).Rows(0)("NO_RADICACION").ToString()
                valapr = ds.Tables(0).Rows(0)("VALAPR").ToString()
                Me.txtValorAprobado.Text = If(String.IsNullOrWhiteSpace(valapr), "0", valapr)
            End If

            ' Consulta a VALIDACION_CORREO_SISTEMA (CORREGIDOS LOS NOMBRES DE COLUMNAS)
            sql = $"SELECT TOP 1 * FROM {database}..VALIDACION_CORREO_SISTEMA WHERE ID = '{Id}' "
            ds = cls.CrearDS(sql)
            If ds.Tables(0).Rows.Count > 0 Then
                Dim row = ds.Tables(0).Rows(0)
                Me.txtNumRadicadoPosExi.Text = row("NO_RADICACION").ToString()
                Me.txtNumIdentificacionPosExi.Text = row("Cedula").ToString()

                ' NitAportante en lugar de NIT
                Dim nitAportante As String = row("NitAportante").ToString()
                sql = $"SELECT EMPRESA FROM {database}..EMPRESAS WHERE NIT = '{nitAportante}'"
                Dim dsDos As DataSet = cls.CrearDS(sql)
                If dsDos.Tables(0).Rows.Count > 0 Then
                    Me.txtNitPosExi.Text = nitAportante & " - " & dsDos.Tables(0).Rows(0)("EMPRESA").ToString()
                Else
                    Me.txtNitPosExi.Text = nitAportante
                End If

                Me.txtDiagnosticoPosExi.Text = row("Estado").ToString()
                Me.txtFecFFPosExi.Text = Convert.ToDateTime(row("FechaCreacion")).ToString("yyyy-MM-dd")
                Me.txtFecIniciaPosExi.Text = Convert.ToDateTime(row("FechaInicio")).ToString("yyyy-MM-dd")
                Me.txtFecFinalPosExi.Text = Convert.ToDateTime(row("FechaFin")).ToString("yyyy-MM-dd")

                Dim diasTexto As String = row("DiasPagar").ToString()
                Me.txtDiasIncPosExi.Text = If(String.IsNullOrWhiteSpace(diasTexto), "0", diasTexto)
                Me.txtOriEnfermedadPosExi.Text = row("causal").ToString()
                Me.txtEps.Text = row("Eps").ToString()
                Me.txtTipoContinPosExi.Text = row("NumeroEps").ToString()
                Me.txtTipoAtePosExi.Text = row("NumeroSolicitud").ToString()
                Me.txtValor.Text = row("VALOR_PAGADO").ToString() ' El nuevo campo agregado
            End If

            Dim noRadicacionCarga As String = ""
            Dim nitCarga As String = ""
            Dim numIdCarga As String = ""

            ' CORREGIDO: Cambiar NUMERO_IDENTIFICACION por Cedula y No_Radicacion por NO_RADICACION
            Dim sqlPago As String = $"SELECT NO_RADICACION, NitAportante, Cedula FROM {database}..VALIDACION_CORREO_SISTEMA WHERE ID = '{Id}'"
            Dim dsPago As DataSet = cls.CrearDS(sqlPago)
            If dsPago.Tables(0).Rows.Count > 0 Then
                noRadicacionCarga = dsPago.Tables(0).Rows(0)("NO_RADICACION").ToString().Trim()
                nitCarga = dsPago.Tables(0).Rows(0)("NitAportante").ToString().Trim()
                numIdCarga = dsPago.Tables(0).Rows(0)("Cedula").ToString().Trim()
            End If

            Dim dt As DataTable
            If noRadicacionCarga <> "" AndAlso nitCarga <> "" AndAlso numIdCarga <> "" Then
                sql = $"SELECT TOP 1 * FROM {database}..RADICACIONES WHERE " &
      $"NO_RADICACION = '{noRadicacionCarga}' AND NIT = '{nitCarga}' AND NUMERO_IDENTIFICACION = '{numIdCarga}'"
                ds = cls.CrearDS(sql)
                dt = ds.Tables(0)
            Else
                sql = $"SELECT TOP 1 * FROM {database}..RADICACIONES WHERE NUMRAD = '{NUMRAD}'"
                ds = cls.CrearDS(sql)
                dt = ds.Tables(0)
            End If

            If dt.Rows.Count = 0 Then
                sql = $"SELECT TOP 1 * FROM {database}..RADICACIONES WHERE " &
          $"NIT = '{nit}' AND NUMERO_IDENTIFICACION = '{numeroId}' AND (" &
          $"FECHA_INICIO_INCAPACIDAD = '{fechaInicio}' OR " &
          $"DATEADD(DAY, 1, FECHA_INICIO_INCAPACIDAD) = '{fechaInicio}' OR " &
          $"DATEADD(DAY, -1, FECHA_INICIO_INCAPACIDAD) = '{fechaInicio}' OR " &
          $"DATEADD(DAY, DIAS_INCAPACIDAD, FECHA_INICIO_INCAPACIDAD) = '{fechaInicio}' OR " &
          $"FECHA_FIN_INCAPACIDAD = '{fechaFin}' OR " &
          $"DATEADD(DAY, 1, FECHA_FIN_INCAPACIDAD) = '{fechaFin}' OR " &
          $"DATEADD(DAY, -1, FECHA_FIN_INCAPACIDAD) = '{fechaFin}')" &
          " ORDER BY CASE " &
          $"WHEN FECHA_INICIO_INCAPACIDAD = '{fechaInicio}' THEN 0 " &
          $"WHEN DATEADD(DAY, DIAS_INCAPACIDAD, FECHA_INICIO_INCAPACIDAD) = '{fechaInicio}' THEN 1 " &
          "ELSE 2 END"
                ds = cls.CrearDS(sql)
                dt = ds.Tables(0)
            End If
            Debug.WriteLine("CONSULTA DE POSIBLE EXISTE: " & sql)

            If dt.Rows.Count > 0 Then
                Dim row = dt.Rows(0)
                Me.txtNumRadicado.Text = row("NO_RADICACION").ToString()
                Me.txtNumIdentificacion.Text = row("NUMERO_IDENTIFICACION").ToString()
                Me.txtProrroga.Text = row("PRORGA").ToString()
                Dim nitEmpresa As String = row("NIT").ToString()
                ddlNit.ClearSelection()
                Dim item As ListItem = ddlNit.Items.FindByValue(nitEmpresa)
                If item IsNot Nothing Then
                    item.Selected = True
                End If
                Me.txtDiagnostico.Text = row("DIAGNOSTICO").ToString()
                Me.txtObservaciones.Text = row("OBSERV").ToString()
                Me.txtFecFF.Text = Convert.ToDateTime(row("FECHA_RECEPCION")).ToString("yyyy-MM-dd")
                Me.txtFecInicia.Text = Convert.ToDateTime(row("FECHA_INICIO_INCAPACIDAD")).ToString("yyyy-MM-dd")
                Me.txtFecFinal.Text = Convert.ToDateTime(row("FECHA_FIN_INCAPACIDAD")).ToString("yyyy-MM-dd")
                Me.txtValorIncap.Text = row("VALINC").ToString()
                Dim diasTexto As String = row("DIAS_INCAPACIDAD").ToString()
                Me.txtDiasInc.Text = If(String.IsNullOrWhiteSpace(diasTexto), "0", diasTexto)
                sql = $"SELECT APELLIDOS_NOMBRES FROM {database}..EMPLEADO WHERE NUMERO_IDENTIFICACION = '{row("NUMERO_IDENTIFICACION")}'"
                Dim dsDos As DataSet = cls.CrearDS(sql)
                If dsDos.Tables(0).Rows.Count > 0 Then
                    Me.txtNombre.Text = dsDos.Tables(0).Rows(0)("APELLIDOS_NOMBRES").ToString()
                End If
                Dim itemOri As ListItem = ddlOriEnfermedad.Items.FindByValue(row("ORIGEN_ENFERMEDAD").ToString().Trim())
                If itemOri IsNot Nothing Then itemOri.Selected = True

                Dim itemCon As ListItem = ddlTipoContin.Items.FindByValue(row("TIPO_CONTINGENCIA").ToString().Trim())
                If itemCon IsNot Nothing Then itemCon.Selected = True

                Dim itemAte As ListItem = ddlTipoAte.Items.FindByValue(row("TIPO_ATENCION").ToString().Trim())
                If itemAte IsNot Nothing Then itemAte.Selected = True
                Me.txtTramite.Text = ObtenerDescripcion("TRAMITES", "DESCRIPCION_TRAMITE", "TRAMITE", row("TRAMITE"))
                Me.btnRegresar.Visible = True
                cargarListadoCargaPagos()
                CargarContabilidad()
            End If
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub
    Private Sub CargarContabilidad()
        Try
            Dim numeroIdentificacion As String = Me.txtNumIdentificacion.Text.Trim().Replace("'", "''")
            Dim FechaInicio As String = Me.txtFecInicia.Text.Trim()
            Dim FechaFin As String = Me.txtFecFinal.Text.Trim()
            Dim numrad = Session("numRadicado")
            Dim sql As String = "SELECT R.NO_RADICACION, R.DIAGNOSTICO,R.DIAS_INCAPACIDAD, R.VALINC,R.FECHA_INICIO_INCAPACIDAD, R.FECHA_FIN_INCAPACIDAD, " &
            "R.FECHA_RECEPCION, R.ESTADO_INCAPACIDAD, RT.VALAPR " &
            "FROM " & database & "..RADICACIONES R " &
            "LEFT JOIN " & database & "..RTAEPS RT ON R.NUMRAD=RT.NUMRAD " &
            "WHERE R.NUMRAD<> '" & numrad & "' AND R.NUMERO_IDENTIFICACION = '" & numeroIdentificacion & "' "
            If Not String.IsNullOrEmpty(FechaInicio) AndAlso Not String.IsNullOrEmpty(FechaFin) Then
                sql &= "AND ( " &
                   "(R.FECHA_INICIO_INCAPACIDAD BETWEEN DATEADD(DAY, -30, '" & FechaInicio & "') AND DATEADD(DAY, 30, '" & FechaFin & "')) " &
                   "OR " &
                   "(R.FECHA_FIN_INCAPACIDAD BETWEEN DATEADD(DAY, -30, '" & FechaInicio & "') AND DATEADD(DAY, 30, '" & FechaFin & "')) " &
                   "OR " &
                   "('" & FechaInicio & "' BETWEEN R.FECHA_INICIO_INCAPACIDAD AND R.FECHA_FIN_INCAPACIDAD) " &
                   "OR " &
                   "('" & FechaFin & "' BETWEEN R.FECHA_INICIO_INCAPACIDAD AND R.FECHA_FIN_INCAPACIDAD) " &
                   ") "
            End If
            sql &= "ORDER BY R.FECHA_RECEPCION ASC"
            Dim ds As DataSet = cls.CrearDS(sql)
            gvContabilidad.DataSource = ds
            gvContabilidad.DataBind()
        Catch ex As Exception
            reportarError("Error al cargar historial: " & ex.Message)
        End Try
    End Sub
    Private Sub cargarListadoCargaPagos()
        Try
            Dim numrad = Session("numRadicado")
            sql = "SELECT NUMRAD, IDPAGO, NUMDIAREC, VALAPR, NUMAUTPAG, FECCOB, OBSERV, FECPAG, NUMCOMPAG " &
                      "FROM " & database & "..HISPAGOS " &
                      "WHERE NUMRAD = '" & numrad & "' " &
                      "ORDER BY FECPAG DESC"
            ds = cls.CrearDS(sql)
            Me.grdConfi.DataSource = ds.Tables(0)
            Me.grdConfi.DataBind()
            Me.btnRegistrar.Text = "Actualizar"
            Me.btnRegresar.Visible = True
            Debug.WriteLine("Filas en GridView: " & ds.Tables(0).Rows.Count.ToString())
        Catch ex As Exception
            reportarError("Error en cargarListadoCargaPagos: " & ex.Message)
            Me.grdConfi.Visible = False
        End Try
    End Sub
    Private Sub reportarAdvertenciaDos(ByVal pi_sMensaje As String)
        Try
            Me.lblAdvertenciaDos.Text = pi_sMensaje
            Me.lblAdvertenciaDos.Visible = True
            Me.imgAdvertenciaDos.Visible = True
        Catch ex As Exception
            Me.lblAdvertenciaDos.Text = ex.Message
            Me.lblAdvertenciaDos.Visible = True
            Me.imgAdvertenciaDos.Visible = True
        End Try
    End Sub
    Private Function ObtenerDescripcion(tabla As String, campoDescripcion As String, campoClave As String, valor As Object) As String
        Try
            Dim sql = $"SELECT {campoDescripcion} FROM {database}..{tabla} WHERE {campoClave} = '{valor}'"
            Dim ds = cls.CrearDS(sql)
            If ds.Tables(0).Rows.Count > 0 Then
                Return ds.Tables(0).Rows(0)(campoDescripcion).ToString()
            End If
        Catch
        End Try
        Return ""
    End Function
    Protected Sub grdConfi_PageIndexChanging(ByVal sender As Object, ByVal e As GridViewPageEventArgs)
        Try
            Me.grdConfi.PageIndex = e.NewPageIndex
        Catch ex As Exception
            reportarErrorDos(ex.Message)
        End Try
    End Sub
    Protected Sub btnGuardarCambios_Click(ByVal sender As Object, ByVal e As EventArgs) Handles btnGuardarCambios.Click
        Try
            Dim numrad = Session("numRadicado")
            Dim Id As String = Session("ID")
            Dim fechaFin As DateTime
            Dim fechaInicio As DateTime
            Dim fechaFinStr As String
            Dim fechaInicioStr As String

            If String.IsNullOrEmpty(numrad) Then
                reportarError("No se encontró el número de radicado en la sesión.")
                Exit Sub
            End If
            If String.IsNullOrEmpty(ddlNit.SelectedValue) Then
                reportarError("Debe seleccionar una empresa.")
                Exit Sub
            End If

            Dim nitSeleccionado As String = ddlNit.SelectedValue.Trim()
            Dim numeroIdentificacion As String = Me.txtNumIdentificacion.Text.Trim().Replace("'", "''")
            Dim diagnostico As String = Me.txtDiagnostico.Text.Trim().Replace("'", "''")
            Dim fechaRecepcion As String = If(String.IsNullOrEmpty(Me.txtFecFF.Text), "NULL", "'" & Convert.ToDateTime(Me.txtFecFF.Text).ToString("yyyy-MM-dd") & "'")
            fechaInicioStr = If(String.IsNullOrEmpty(Me.txtFecInicia.Text), "NULL", "'" & Convert.ToDateTime(Me.txtFecInicia.Text).ToString("yyyy-MM-dd") & "'")
            fechaFinStr = If(String.IsNullOrEmpty(Me.txtFecFinal.Text), "NULL", "'" & Convert.ToDateTime(Me.txtFecFinal.Text).ToString("yyyy-MM-dd") & "'")
            Dim diasIncapacidad As String = If(String.IsNullOrEmpty(Me.txtDiasInc.Text), "0", Me.txtDiasInc.Text.Trim())
            Dim NoRadicacion As String = If(String.IsNullOrEmpty(Me.txtNumRadicado.Text), "0", Me.txtNumRadicado.Text.Trim())
            Dim NoComprobante As String = Me.txtOriEnfermedadPosExi.Text.Trim()
            Dim diasIncapacidadp As String = If(String.IsNullOrEmpty(Me.txtDiasIncPosExi.Text), "0", Me.txtDiasIncPosExi.Text.Trim())
            Dim ValorPagado As String = If(String.IsNullOrEmpty(Me.txtValor.Text), "0", Me.txtValor.Text.Trim())
            Dim valorIncap As String = If(String.IsNullOrEmpty(Me.txtValorIncap.Text), "0", Me.txtValorIncap.Text.Trim())
            Dim Observaciones As String = If(String.IsNullOrEmpty(Me.txtObservaciones.Text), "0", Me.txtObservaciones.Text.Trim())
            Dim origenEnfermedad As String = ddlOriEnfermedad.SelectedValue
            Dim TiposContinge As String = ddlTipoContin.SelectedValue
            Dim TiposAtencio As String = ddlTipoAte.SelectedValue
            Dim prorroga As String = Me.txtProrroga.Text.Trim().Replace("'", "''")

            If DateTime.TryParse(Me.txtFecInicia.Text, fechaInicio) AndAlso DateTime.TryParse(Me.txtFecFinal.Text, fechaFin) Then
                Dim diferencia As TimeSpan = fechaFin - fechaInicio
                Dim diferenciaEnDias As Integer = diferencia.Days + 1
                diasIncapacidad = diferenciaEnDias.ToString()
            Else
                If Not String.IsNullOrEmpty(Me.txtFecInicia.Text) OrElse Not String.IsNullOrEmpty(Me.txtFecFinal.Text) Then
                    reportarError("No se lograron convertir las fechas")
                    Exit Sub
                End If
            End If

            sql = "UPDATE " & database & "..RADICACIONES SET " &
              "NIT = '" & nitSeleccionado & "', " &
              "NUMERO_IDENTIFICACION = '" & numeroIdentificacion & "', " &
              "DIAGNOSTICO = '" & diagnostico & "', " &
              "FECHA_RECEPCION = " & fechaRecepcion & ", " &
              "FECHA_INICIO_INCAPACIDAD = " & fechaInicioStr & ", " &
              "FECHA_FIN_INCAPACIDAD = " & fechaFinStr & ", " &
              "ORIGEN_ENFERMEDAD = " & origenEnfermedad & ", " &
              "TIPO_CONTINGENCIA = " & TiposContinge & ", " &
              "TIPO_ATENCION = " & TiposAtencio & ", " &
              "DIAS_INCAPACIDAD = " & diasIncapacidad & ", " &
              "OBSERV = '" & Observaciones & "', " &
              "VALINC = " & valorIncap & ", " &
              "PRORGA = '" & prorroga & "' " &
              "WHERE NUMRAD = '" & numrad & "'"
            cls.Ejecutar(sql)

            Dim sqlEstado As String = "SELECT ESTADO_CARGA, DIAS_RECONOCIDOS FROM " & database &
                                  "..PAGOS_RESULTADO_CARGA WHERE ID = '" & Id & "'"
            Dim dtEstado As DataTable = cls.CargarDT(sqlEstado)
            If dtEstado IsNot Nothing AndAlso dtEstado.Rows.Count > 0 Then
                Dim estadoCarga As String = dtEstado.Rows(0)("ESTADO_CARGA").ToString().Trim()
                Dim diasReconocidos As Integer = 0
                Integer.TryParse(dtEstado.Rows(0)("DIAS_RECONOCIDOS").ToString(), diasReconocidos)
                If estadoCarga = "Mayores dias pagados" Or estadoCarga = "Cambio de origen" Then
                    Dim diasIncInt As Integer = 0
                    Integer.TryParse(diasIncapacidad, diasIncInt)
                    Dim diasIncapacidadpInt As Integer = 0
                    Integer.TryParse(diasIncapacidadp, diasIncapacidadpInt)
                    Dim nuevoEstado As String = If(diasIncapacidadpInt > diasIncInt,
                               "Mayores dias pagados",
                               "Ok")
                    sql = "UPDATE " & database & "..PAGOS_RESULTADO_CARGA SET " &
                      "DIAS_RECONOCIDOS = " & diasIncapacidadp & ", " &
                      "VALOR_PAGADO = " & ValorPagado & ", " &
                      "RC_NO_COMPROBANTE_PAGO = " & If(String.IsNullOrEmpty(NoComprobante), "NULL", "'" & NoComprobante & "'") & ", " &
                      "ESTADO_CARGA = '" & nuevoEstado & "' " &
                      "WHERE ID = '" & Id & "'"
                Else
                    sql = "UPDATE " & database & "..PAGOS_RESULTADO_CARGA SET " &
                      "DIAS_RECONOCIDOS = " & diasIncapacidadp & ", " &
                      "VALOR_PAGADO = " & ValorPagado & ", " &
                      "RC_NO_COMPROBANTE_PAGO = '" & NoComprobante & "' " &
                      "WHERE ID = '" & Id & "'"
                End If
            Else
                sql = "UPDATE " & database & "..PAGOS_RESULTADO_CARGA SET " &
                  "DIAS_RECONOCIDOS = " & diasIncapacidadp & ", " &
                  "VALOR_PAGADO = " & ValorPagado & ", " &
                  "RC_NO_COMPROBANTE_PAGO = '" & NoComprobante & "' " &
                  "WHERE ID = '" & Id & "'"
            End If
            cls.Ejecutar(sql)
            Dim logSql As String = "INSERT INTO logs (log_message, Fecha, Nivel, USUARIO, PROCESO) " &
                   "VALUES ('Actualización de radicación - NUMRAD: " & numrad & "', " &
                   "(SYSDATETIMEOFFSET() AT TIME ZONE 'UTC' AT TIME ZONE 'SA Pacific Standard Time'), " &
                   "'INFO', '" & Session("usuario") & "', 'Modificar Radicación')"
            cls.Ejecutar(logSql)
            cargardetalle()
            ocultarMensajes()
            reportarExito("Los cambios se guardaron correctamente.")

        Catch ex As Exception
            reportarError("Error al guardar los cambios: " & ex.Message)
        End Try
    End Sub
    Protected Sub btnDescargarPDF_Click(sender As Object, e As EventArgs)
        Try
            Dim nit As String = Session("nitSel")
            Dim numIdentificacion As String = Me.txtNumIdentificacion.Text
            Dim numRadicado As String = Me.txtNumRadicado.Text & ".pdf"
            Dim shareClient As New ShareClient(connectionStringAzure, shareName)
            Dim directoryClient As ShareDirectoryClient = shareClient.GetDirectoryClient(nit & "/" & numIdentificacion)
            Dim fileClient As ShareFileClient = directoryClient.GetFileClient(numRadicado)
            If fileClient.Exists() Then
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
    Private Sub reportarErrorDos(ByVal pi_sError As String)
        Try
            Me.lblErrorDos.Text = pi_sError
            Me.lblErrorDos.Visible = True
            Me.imgErrorDos.Visible = True
        Catch ex As Exception
            Me.lblErrorDos.Text = ex.Message
            Me.lblErrorDos.Visible = True
            Me.imgErrorDos.Visible = True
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
    Private Sub ocultarMensajes()
        Try
            Me.lblError.Text = ""
            Me.lblError.Visible = False
            Me.imgError.Visible = False
            Me.lblAdvertencia.Text = ""
            Me.lblAdvertencia.Visible = False
            Me.imgAdvertencia.Visible = False
            Me.lblExito.Text = ""
            Me.lblExito.Visible = False
            Me.imgExito.Visible = False
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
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