Imports Azure.Storage.Files.Shares

Public Class CargarManualRecursosHumanos
    Inherits System.Web.UI.Page
#Region "Propiedades Forma"
    Dim cls As New clsDatos
    Dim sql As String
    Dim ds As DataSet
    Dim dsDos As DataSet
    Dim database As String = ConfigurationManager.ConnectionStrings("database").ConnectionString
#End Region
    Protected Sub Page_Load(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.Load
        Try
            If Not IsPostBack Then
                Dim secuencial = Session("secuencial")
                If secuencial Is Nothing Then
                    Throw New Exception("No se encontró el valor 'secuencial' en la sesión.")
                End If
                Dim sql As String = "SELECT * FROM " & database & "..Recursos_Humanos " &
                                "WHERE SECUENCIAL_INCAPACIDAD = '" & secuencial & "'"
                Dim ds As DataSet = cls.CrearDS(sql)
                If ds IsNot Nothing AndAlso ds.Tables.Count > 0 AndAlso ds.Tables(0).Rows.Count > 0 Then
                    Dim row = ds.Tables(0).Rows(0)
                    hdfSecuancial.Value = row("SECUENCIAL_INCAPACIDAD").ToString()
                    hdfId.Value = row("SECUENCIAL_INCAPACIDAD").ToString()
                    hdfNumeroIdenti.Value = row("NUMERO_IDENTIFICACION").ToString()
                    hdfFecIni.Value = row("FECHA_INICIO").ToString()
                    hdfFecFin.Value = row("FECHA_FIN").ToString()
                    hdfDias.Value = row("NUMERO_DIAS").ToString()
                Else
                    Throw New Exception("No se encontró información en Recursos_Humanos para el secuencial indicado.")
                End If
                sql = "SELECT NIT FROM " & database & "..empresas " &
                  "WHERE CODEMP = '" & Session("empresa") & "'"
                ds = cls.CrearDS(sql)
                If ds IsNot Nothing AndAlso ds.Tables.Count > 0 AndAlso ds.Tables(0).Rows.Count > 0 Then
                    hdfNit.Value = ds.Tables(0).Rows(0)("NIT").ToString()
                Else
                    Throw New Exception("No se encontró el NIT para la empresa.")
                End If
                cargardetalle()
            End If
        Catch ex As Exception
            reportarError("Error en Page_Load: " & ex.Message)
        End Try
    End Sub
#Region "Acciones objetos"
    Protected Sub btnRegistrar_Click(ByVal sender As Object, ByVal e As EventArgs) Handles btnRegistrar.Click
        Try
            Dim observacion As String = Me.ObservacionHidden.Value.Trim().Replace("'", "''")


            If String.IsNullOrWhiteSpace(observacion) Then
                reportarError("Debe seleccionar una observación válida.")
                Exit Sub
            End If

            Dim valorErrorCarga As String = If(observacion.ToUpper().Contains("REPETIDA"), observacion, "Ok")

            sql = "UPDATE " & database & "..Recursos_Humanos SET " &
              " ERROR_CARGA = '" & valorErrorCarga & "', " &
              " OBSERVACIONES = '" & observacion & "'" &
              " WHERE SECUENCIAL_INCAPACIDAD = '" & Me.hdfSecuancial.Value & "' AND " &
              " NUMERO_IDENTIFICACION = '" & Me.hdfNumeroIdenti.Value & "' AND " &
              " FECHA_INICIO = '" & CDate(Me.hdfFecIni.Value).ToString("yyyy-MM-dd") & "'"
            cls.Ejecutar(sql)


            If Me.hdfSecuancial.Value.Trim() <> Me.txtNumRadicadoPosExi.Text.Trim() Then
                Dim nuevoSecuencial As String = Me.hdfSecuancial.Value.Trim()
                Dim numRadicado As String = Me.txtNumRadicado.Text.Trim()
                Dim numeroIdentificacion As String = Me.hdfNumeroIdenti.Value.Trim()

                Dim sqlUpdate As String = $"UPDATE {database}..RADICACIONES " &
                                      $"SET TXTMEDTELCTO = '{nuevoSecuencial}' " &
                                      $"WHERE NO_RADICACION = '{numRadicado}' AND NUMERO_IDENTIFICACION = '{numeroIdentificacion}'"
                cls.Ejecutar(sqlUpdate)
            End If
            Dim logSql As String = "INSERT INTO logs (log_message, Fecha, Nivel, USUARIO, PROCESO) " &
                               "VALUES ('Actualización en Recursos Humanos - SECUENCIAL_INCAPACIDAD: " & Me.hdfSecuancial.Value & "', " &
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

    Protected Sub btnRepetida_Click(ByVal sender As Object, ByVal e As EventArgs) Handles btnRepetida.Click
        Try
            sql = " UPDATE " & database & "..Recursos_Humanos SET " &
            " ERROR_CARGA = 'No se encuentran' " &
            " WHERE SECUENCIAL_INCAPACIDAD = '" & Me.hdfSecuancial.Value.ToString().Trim() & "' AND " &
            " NUMERO_IDENTIFICACION = '" & Me.hdfNumeroIdenti.Value.ToString().Trim() & "' AND " &
            " FECHA_INICIO = '" & CDate(Me.hdfFecIni.Value).ToString("yyyy-MM-dd") & "'"
            cls.Ejecutar(sql)
            Dim logSql As String = "INSERT INTO logs (log_message, Fecha, Nivel, USUARIO, PROCESO) " &
                               "VALUES ('Se actualizo estado no se encuentra en FYF consultores SECUENCIAL_INCAPACIDAD: " & Me.hdfSecuancial.Value & "', " &
                               "(SYSDATETIMEOFFSET() AT TIME ZONE 'UTC' AT TIME ZONE 'SA Pacific Standard Time'), 'INFO', '" & Session("usuario") & "', 'Actualizar Recursos H')"
            cls.Ejecutar(logSql)
            ocultarProcesamientoOk()
            ocultarMensajes()
            reportarExito("Se actualizó correctamente")
            Me.btnRegresar.Visible = True
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub
    Protected Sub btnRegresar_Click(ByVal sender As Object, ByVal e As EventArgs) Handles btnRegresar.Click
        Try
            Response.Redirect("~/ListadoRecursosHumanos.aspx", False)
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub
#End Region
#Region "Funciones empleado"
    Private Sub cargardetalle()
        Try
            Dim fechaInicio As String = CDate(Me.hdfFecIni.Value).ToString("yyyy-MM-dd")
            Dim numeroId As String = Me.hdfNumeroIdenti.Value.ToString().Trim()
            Dim Secuancial As String = Me.hdfSecuancial.Value.ToString().Trim()
            Dim idRegistro As String = Me.hdfId.Value.ToString().Trim()
            Dim nit As String = Me.hdfNit.Value.ToString().Trim()
            Dim fechaFin As String = CDate(Me.hdfFecFin.Value).ToString("yyyy-MM-dd")
            Dim diagnostico As String = Me.hdfDias.Value.ToString().Trim()
            Dim sql As String = $"SELECT APELLIDOS_NOMBRES FROM {database}..Recursos_Humanos WHERE NUMERO_IDENTIFICACION = '{numeroId}'"
            Dim ds As DataSet = cls.CrearDS(sql)
            If ds.Tables(0).Rows.Count > 0 Then
                Me.txtNombrePosExi.Text = ds.Tables(0).Rows(0)("APELLIDOS_NOMBRES").ToString()
            End If
            sql = $"SELECT TOP 1 * FROM {database}..Recursos_Humanos WHERE NIT = '{nit}' AND NUMERO_IDENTIFICACION = '{numeroId}' AND FECHA_INICIO = '{fechaInicio}' AND SECUENCIAL_INCAPACIDAD = '{idRegistro}'"
            ds = cls.CrearDS(sql)
            If ds.Tables(0).Rows.Count > 0 Then
                Dim row = ds.Tables(0).Rows(0)
                Me.txtNumRadicadoPosExi.Text = row("SECUENCIAL_INCAPACIDAD").ToString()
                Me.txtNumIdentificacionPosExi.Text = row("NUMERO_IDENTIFICACION").ToString()
                Me.txtNitPosExi.Text = row("NIT").ToString()
                Me.txtDiagnosticoPosExi.Text = row("CONCEPTO").ToString()
                Me.txtFecFFPosExi.Text = Convert.ToDateTime(row("FECHA_RADICACION")).ToString("yyyy-MM-dd")
                Me.txtFecIniciaPosExi.Text = Convert.ToDateTime(row("FECHA_INICIO")).ToString("yyyy-MM-dd")
                Me.txtFecFinalPosExi.Text = Convert.ToDateTime(row("FECHA_FIN")).ToString("yyyy-MM-dd")
                Dim diasTexto As String = row("NUMERO_DIAS").ToString()
                Me.txtDiasIncPosExi.Text = If(String.IsNullOrWhiteSpace(diasTexto), "0", diasTexto)
                Me.txtOriEnfermedadPosExi.Text = row("NOMBRE_CONCEPTO").ToString()
                Me.txtTipoContinPosExi.Text = row("TIPO_INCAP").ToString()
                Me.txtTipoAtePosExi.Text = row("OBSERVACIONES").ToString()
                Me.txtValor.Text = row("VALOR_INCAP").ToString()
                Me.txtTramitePosExi.Text = row("NUMERO_INCAPACIDAD").ToString()
            End If
            sql = $"SELECT TOP 1 * FROM {database}..RADICACIONES WHERE " &
              $"NIT = '{nit}' AND NUMERO_IDENTIFICACION = '{numeroId}' AND " &
              $"TXTMEDTELCTO = '{Me.txtNumRadicadoPosExi.Text}'"
            ds = cls.CrearDS(sql)
            Dim dt As DataTable = ds.Tables(0)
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
                Me.txtNit.Text = row("NIT").ToString()
                Me.txtDiagnostico.Text = row("DIAGNOSTICO").ToString()
                Me.txtFecFF.Text = Convert.ToDateTime(row("FECHA_RECEPCION")).ToString("yyyy-MM-dd")
                Me.txtFecInicia.Text = Convert.ToDateTime(row("FECHA_INICIO_INCAPACIDAD")).ToString("yyyy-MM-dd")
                Me.txtFecFinal.Text = Convert.ToDateTime(row("FECHA_FIN_INCAPACIDAD")).ToString("yyyy-MM-dd")
                Me.txtValorIncap.Text = row("VALINC").ToString()
                Me.txtsecuencial.Text = row("TXTMEDTELCTO").ToString()
                Dim diasTexto As String = row("DIAS_INCAPACIDAD").ToString()
                Me.txtDiasInc.Text = If(String.IsNullOrWhiteSpace(diasTexto), "0", diasTexto)
                sql = $"SELECT APELLIDOS_NOMBRES FROM {database}..EMPLEADO WHERE NUMERO_IDENTIFICACION = '{row("NUMERO_IDENTIFICACION")}'"
                Dim dsDos As DataSet = cls.CrearDS(sql)
                If dsDos.Tables(0).Rows.Count > 0 Then
                    Me.txtNombre.Text = dsDos.Tables(0).Rows(0)("APELLIDOS_NOMBRES").ToString()
                End If
                Me.txtOriEnfermedad.Text = ObtenerDescripcion("ORIGEN_ENFERMEDADES", "DESCRIPCION_ORIGEN_ENFERMEDAD", "ORIGEN_ENFERMEDAD", row("ORIGEN_ENFERMEDAD"))
                Me.txtTipoContin.Text = ObtenerDescripcion("TIPOS_CONTINGENCIAS", "DESCRIPCION_TIPO_CONTINGENCIA", "TIPO_CONTINGENCIA", row("TIPO_CONTINGENCIA"))
                Me.txtTipoAte.Text = ObtenerDescripcion("TIPOS_ATENCION", "DESCRIPCION_TIPO_ATENCION", "TIPO_ATENCION", row("TIPO_ATENCION"))
                Me.txtTramite.Text = ObtenerDescripcion("TRAMITES", "DESCRIPCION_TRAMITE", "TRAMITE", row("TRAMITE"))
                Me.btnRegresar.Visible = True
            End If
        Catch ex As Exception
            reportarError(ex.Message)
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
    Protected Sub btnDescargarPDF_Click(sender As Object, e As EventArgs)
        Try
            Dim nit As String = Me.txtNit.Text
            Dim numIdentificacion As String = Me.txtNumIdentificacion.Text
            Dim numRadicado As String = Me.txtNumRadicado.Text & ".pdf"
            Dim connectionString As String = "DefaultEndpointsProtocol=https;AccountName=servidorarchivoforero;AccountKey=TKR29atB6eStFyi5m1EGd1qzTFJ34520P7FEnvd57ULbWVItiluCIf+kUv/VzzGchOe0DYVzGgDv6OnnbpC7Fw==;EndpointSuffix=core.windows.net"
            Dim shareName As String = "soportes"
            Dim shareClient As New ShareClient(connectionString, shareName)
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