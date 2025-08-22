Public Class RegistrarDocumentos
    Inherits System.Web.UI.Page
#Region "Propiedades Forma"
    Dim cls As New clsDatos
    Dim sql As String
    Dim ds As DataSet
    Dim dsDos As DataSet
    Dim azureFile As New AzureFile
    Dim correo As New Correo
    Dim database As String = ConfigurationManager.ConnectionStrings("database").ConnectionString

#End Region
#Region "Acciones Forma"
    Protected Sub Page_Load(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.Load
    End Sub
#End Region
#Region "Acciones objetos"
    Protected Sub btnConsultar_Click(ByVal sender As Object, ByVal e As EventArgs) Handles btnConsultar.Click
        Try
            If Me.txtNumIdentificacion.Text.ToString().Trim() <> "" And Me.txtNumRadWeb.Text.ToString().Trim() <> "" Then
                sql = "SELECT * FROM " & database & "..RADICACIONES_FORMULARIOS " &
                    "WHERE NUMERO_IDENTIFICACION = '" & Me.txtNumIdentificacion.Text.ToString().Trim() & "' AND " &
                    "NUM_RADICACION_WEB = '" & Me.txtNumRadWeb.Text.ToString().Trim() & "' AND " &
                    "NIT = '860015536'"
                ds = cls.CrearDS(sql)
                If ds.Tables(0).Rows.Count <> 0 Then
                    sql = "SELECT * FROM " & database & "..EMPLEADOS_FORM " &
                        "WHERE NUMERO_IDENTIFICACION = '" & Me.txtNumIdentificacion.Text.ToString().Trim() & "'"
                    dsDos = cls.CrearDS(sql)
                    Me.hdfNumIden.Value = Me.txtNumIdentificacion.Text.ToString().Trim()
                    Me.hdfNumRadWeb.Value = Me.txtNumRadWeb.Text.ToString().Trim()
                    Me.hdfCorreo.Value = dsDos.Tables(0).Rows(0).Item("EMAIL").ToString().Trim()
                    Me.hdfNombre.Value = dsDos.Tables(0).Rows(0).Item("APELLIDOS_NOMBRES").ToString().Trim()
                    Me.hdfFecInicio.Value = ds.Tables(0).Rows(0).Item("FECHA_INICIA_INCAP")
                    Me.hdfFecFinal.Value = ds.Tables(0).Rows(0).Item("FECHA_FINAL_INCAP")
                    Me.hdfDiasIncap.Value = ds.Tables(0).Rows(0).Item("DIAS_INCAPACIDAD")
                    Me.hdfTipoConting.Value = ds.Tables(0).Rows(0).Item("TIPO_CONTINGENCIA").ToString().Trim()
                    Me.hdfEps.Value = ds.Tables(0).Rows(0).Item("CODEPS").ToString().Trim()
                    Me.hdfIncapMed.Value = ds.Tables(0).Rows(0).Item("DOC_INCAP_MEDICA").ToString().Trim()
                    Me.hdfResumAten.Value = ds.Tables(0).Rows(0).Item("DOC_RESUMEN_ATENCION").ToString().Trim()
                    Me.hdfFotoCedul.Value = ds.Tables(0).Rows(0).Item("DOC_FOTO_CEDULA").ToString().Trim()
                    Me.hdfRegCivNac.Value = ds.Tables(0).Rows(0).Item("DOC_REG_CIV_NACIMIENTO").ToString().Trim()
                    Me.hdfFurips.Value = ds.Tables(0).Rows(0).Item("DOC_FURIPS").ToString().Trim()
                    Me.hdfIncapMedMad.Value = ds.Tables(0).Rows(0).Item("DOC_INCAP_MEDICA_MADRE").ToString().Trim()
                    Me.hdffecRadSis.Value = CDate(ds.Tables(0).Rows(0).Item("FEC_RADICACION_SIST")).ToString("yyyy-MM-dd")
                    Dim mostrarPdfs As Boolean = False
                    If Me.hdfTipoConting.Value = "1" Or Me.hdfTipoConting.Value = "0" Then
                        If ds.Tables(0).Rows(0).Item("DOC_INCAP_MEDICA") = "N" Then
                            Me.pnlDocIncapMedica.Visible = True
                            mostrarPdfs = True
                        End If
                        If ds.Tables(0).Rows(0).Item("DOC_FOTO_CEDULA") = "N" Then
                            Me.pnlDocFotoCedula.Visible = True
                            mostrarPdfs = True
                        End If
                        If ds.Tables(0).Rows(0).Item("DOC_RESUMEN_ATENCION") = "N" Then
                            Me.pnlDocRegisAtencion.Visible = True
                            mostrarPdfs = True
                        End If
                    ElseIf Me.hdfTipoConting.Value = "2" Or Me.hdfTipoConting.Value = "3" Then
                        If ds.Tables(0).Rows(0).Item("DOC_INCAP_MEDICA") = "N" Then
                            Me.pnlDocIncapMedica.Visible = True
                            mostrarPdfs = True
                        End If
                        If ds.Tables(0).Rows(0).Item("DOC_FOTO_CEDULA") = "N" Then
                            Me.pnlDocFotoCedula.Visible = True
                            mostrarPdfs = True
                        End If
                        If ds.Tables(0).Rows(0).Item("DOC_RESUMEN_ATENCION") = "N" Then
                            Me.pnlDocRegisAtencion.Visible = True
                            mostrarPdfs = True
                        End If
                    ElseIf Me.hdfTipoConting.Value = "4" Then
                        If ds.Tables(0).Rows(0).Item("DOC_INCAP_MEDICA") = "N" Then
                            Me.pnlDocIncapMedica.Visible = True
                            mostrarPdfs = True
                        End If
                        If ds.Tables(0).Rows(0).Item("DOC_RESUMEN_ATENCION") = "N" Then
                            Me.pnlDocRegisAtencion.Visible = True
                            mostrarPdfs = True
                        End If
                        If ds.Tables(0).Rows(0).Item("DOC_FOTO_CEDULA") = "N" Then
                            Me.pnlDocFotoCedula.Visible = True
                            mostrarPdfs = True
                        End If
                        If ds.Tables(0).Rows(0).Item("DOC_FURIPS") = "N" Then
                            Me.pnlDocFurip.Visible = True
                            mostrarPdfs = True
                        End If
                    ElseIf Me.hdfTipoConting.Value = "5" Then
                        If ds.Tables(0).Rows(0).Item("DOC_INCAP_MEDICA") = "N" Then
                            Me.pnlDocIncapMedica.Visible = True
                            mostrarPdfs = True
                        End If
                        If ds.Tables(0).Rows(0).Item("DOC_RESUMEN_ATENCION") = "N" Then
                            Me.pnlDocRegisAtencion.Visible = True
                            mostrarPdfs = True
                        End If
                        If ds.Tables(0).Rows(0).Item("DOC_REG_CIV_NACIMIENTO") = "N" Then
                            Me.pnlDocRegisCivil.Visible = True
                            mostrarPdfs = True
                        End If
                        If ds.Tables(0).Rows(0).Item("DOC_FOTO_CEDULA") = "N" Then
                            Me.pnlDocFotoCedula.Visible = True
                            mostrarPdfs = True
                        End If
                    ElseIf Me.hdfTipoConting.Value = "6" Then
                        If ds.Tables(0).Rows(0).Item("DOC_REG_CIV_NACIMIENTO") = "N" Then
                            Me.pnlDocRegisCivil.Visible = True
                            mostrarPdfs = True
                        End If
                        If ds.Tables(0).Rows(0).Item("DOC_INCAP_MEDICA_MADRE") = "N" Then
                            Me.pnlDocIncapMedicaMadre.Visible = True
                            mostrarPdfs = True
                        End If
                        If ds.Tables(0).Rows(0).Item("DOC_FOTO_CEDULA") = "N" Then
                            Me.pnlDocFotoCedula.Visible = True
                            mostrarPdfs = True
                        End If
                    End If
                    If mostrarPdfs Then
                        Me.pnlMayor.Visible = True
                        ocultarMensajesConsulta()
                        ocultarPanelConsulta()
                    Else
                        Me.lblMenConsulta.Text = "Por el momento no es requerido que adjunte algún documento más a su incapacidad registrada con el número de identificación " & Me.txtNumIdentificacion.Text.ToString().Trim() & " asociada al número de radicación web " & Me.txtNumRadWeb.Text.ToString().Trim() & "."
                        Me.lblMenConsulta.Visible = True
                    End If
                Else
                    Me.lblMenConsulta.Text = "No existe una incapacidad registrada con el número de identificación " & Me.txtNumIdentificacion.Text.ToString().Trim() & " asociada al número de radicación web " & Me.txtNumRadWeb.Text.ToString().Trim() & "."
                    Me.lblMenConsulta.Visible = True
                End If
            Else
                Me.lblMenConsulta.Text = "Por favor completar los dos campos."
                Me.lblMenConsulta.Visible = True
            End If
        Catch ex As Exception
        End Try
    End Sub
    Protected Sub btnEnviar_Click(ByVal sender As Object, ByVal e As EventArgs) Handles btnEnviar.Click
        Try
            Dim abrIncapMedica As String = "_IncMed_"
            Dim abrRegisAtencion As String = "_RegAten_"
            Dim abrCedula As String = "_Cedula_"
            Dim abrRegisCivil As String = "_RegCivil_"
            Dim abrFurip As String = "_Furip_"
            Dim nomArcIncapMedica As String
            Dim nomArcRegisAtencion As String
            Dim nomArcCedula As String
            Dim nomArcRegisCivil As String
            Dim nomArcFurip As String
            Dim datoIncapMed As String = "N"
            Dim datoResumAten As String = "N"
            Dim datoFotoCedul As String = "N"
            Dim datoRegCivNac As String = "N"
            Dim datoIncapMedMad As String = "N"
            Dim datoFurips As String = "N"
            Dim resultadoArchivo As Boolean = True
            If Me.hdfTipoConting.Value = "1" Or Me.hdfTipoConting.Value = "0" Then
                If Me.hdfIncapMed.Value = "N" And resultadoArchivo <> False Then
                    nomArcIncapMedica = Me.hdfNumRadWeb.Value & "_" & Me.hdfNumIden.Value & abrIncapMedica & DateTime.Now.ToString("yyyyMMdd") & ".pdf"
                    resultadoArchivo = azureFile.SubirArchivoAzureForm("860015536", Me.txtNumIdentificacion.Text, nomArcIncapMedica, Me.fileIncapMedica.FileContent, Me.hdfNumRadWeb.Value)
                    datoIncapMed = "S"
                End If
                If Me.hdfFotoCedul.Value = "N" And resultadoArchivo <> False Then
                    nomArcCedula = Me.hdfNumRadWeb.Value & "_" & Me.hdfNumIden.Value & abrCedula & DateTime.Now.ToString("yyyyMMdd") & ".pdf"
                    resultadoArchivo = azureFile.SubirArchivoAzureForm("860015536", Me.txtNumIdentificacion.Text, nomArcCedula, Me.fileFotoCedula.FileContent, Me.hdfNumRadWeb.Value)
                    datoFotoCedul = "S"
                End If
                If Me.hdfResumAten.Value = "N" And resultadoArchivo <> False Then
                    nomArcRegisAtencion = Me.hdfNumRadWeb.Value & "_" & Me.hdfNumIden.Value & abrRegisAtencion & DateTime.Now.ToString("yyyyMMdd") & ".pdf"
                    resultadoArchivo = azureFile.SubirArchivoAzureForm("860015536", Me.txtNumIdentificacion.Text, nomArcRegisAtencion, Me.fileRegisAtencion.FileContent, Me.hdfNumRadWeb.Value)
                    datoResumAten = "S"
                End If
            ElseIf Me.hdfTipoConting.Value = "2" Or Me.hdfTipoConting.Value = "3" Then
                If Me.hdfIncapMed.Value = "N" And resultadoArchivo <> False Then
                    nomArcIncapMedica = Me.hdfNumRadWeb.Value & "_" & Me.hdfNumIden.Value & abrIncapMedica & DateTime.Now.ToString("yyyyMMdd") & ".pdf"
                    resultadoArchivo = azureFile.SubirArchivoAzureForm("860015536", Me.txtNumIdentificacion.Text, nomArcIncapMedica, Me.fileIncapMedica.FileContent, Me.hdfNumRadWeb.Value)
                    datoIncapMed = "S"
                End If
                If Me.hdfFotoCedul.Value = "N" And resultadoArchivo <> False Then
                    nomArcCedula = Me.hdfNumRadWeb.Value & "_" & Me.hdfNumIden.Value & abrCedula & DateTime.Now.ToString("yyyyMMdd") & ".pdf"
                    resultadoArchivo = azureFile.SubirArchivoAzureForm("860015536", Me.txtNumIdentificacion.Text, nomArcCedula, Me.fileFotoCedula.FileContent, Me.hdfNumRadWeb.Value)
                    datoFotoCedul = "S"
                End If
                If Me.hdfResumAten.Value = "N" And resultadoArchivo <> False Then
                    nomArcRegisAtencion = Me.hdfNumRadWeb.Value & "_" & Me.hdfNumIden.Value & abrRegisAtencion & DateTime.Now.ToString("yyyyMMdd") & ".pdf"
                    resultadoArchivo = azureFile.SubirArchivoAzureForm("860015536", Me.txtNumIdentificacion.Text, nomArcRegisAtencion, Me.fileRegisAtencion.FileContent, Me.hdfNumRadWeb.Value)
                    datoResumAten = "S"
                End If
            ElseIf Me.hdfTipoConting.Value = "4" Then
                If Me.hdfIncapMed.Value = "N" And resultadoArchivo <> False Then
                    nomArcIncapMedica = Me.hdfNumRadWeb.Value & "_" & Me.hdfNumIden.Value & abrIncapMedica & DateTime.Now.ToString("yyyyMMdd") & ".pdf"
                    resultadoArchivo = azureFile.SubirArchivoAzureForm("860015536", Me.txtNumIdentificacion.Text, nomArcIncapMedica, Me.fileIncapMedica.FileContent, Me.hdfNumRadWeb.Value)
                    datoIncapMed = "S"
                End If
                If Me.hdfResumAten.Value = "N" And resultadoArchivo <> False Then
                    nomArcRegisAtencion = Me.hdfNumRadWeb.Value & "_" & Me.hdfNumIden.Value & abrRegisAtencion & DateTime.Now.ToString("yyyyMMdd") & ".pdf"
                    resultadoArchivo = azureFile.SubirArchivoAzureForm("860015536", Me.txtNumIdentificacion.Text, nomArcRegisAtencion, Me.fileRegisAtencion.FileContent, Me.hdfNumRadWeb.Value)
                    datoResumAten = "S"
                End If
                If Me.hdfFotoCedul.Value = "N" And resultadoArchivo <> False Then
                    nomArcCedula = Me.hdfNumRadWeb.Value & "_" & Me.hdfNumIden.Value & abrCedula & DateTime.Now.ToString("yyyyMMdd") & ".pdf"
                    resultadoArchivo = azureFile.SubirArchivoAzureForm("860015536", Me.txtNumIdentificacion.Text, nomArcCedula, Me.fileFotoCedula.FileContent, Me.hdfNumRadWeb.Value)
                    datoFotoCedul = "S"
                End If
                If Me.hdfFurips.Value = "N" And resultadoArchivo <> False Then
                    nomArcFurip = Me.hdfNumRadWeb.Value & "_" & Me.hdfNumIden.Value & abrFurip & DateTime.Now.ToString("yyyyMMdd") & ".pdf"
                    resultadoArchivo = azureFile.SubirArchivoAzureForm("860015536", Me.txtNumIdentificacion.Text, nomArcFurip, Me.fileFurip.FileContent, Me.hdfNumRadWeb.Value)
                    datoFurips = "S"
                End If
            ElseIf Me.hdfTipoConting.Value = "5" Then
                If Me.hdfIncapMed.Value = "N" And resultadoArchivo <> False Then
                    nomArcIncapMedica = Me.hdfNumRadWeb.Value & "_" & Me.hdfNumIden.Value & abrIncapMedica & DateTime.Now.ToString("yyyyMMdd") & ".pdf"
                    resultadoArchivo = azureFile.SubirArchivoAzureForm("860015536", Me.txtNumIdentificacion.Text, nomArcIncapMedica, Me.fileIncapMedica.FileContent, Me.hdfNumRadWeb.Value)
                    datoIncapMed = "S"
                End If
                If Me.hdfResumAten.Value = "N" And resultadoArchivo <> False Then
                    nomArcRegisAtencion = Me.hdfNumRadWeb.Value & "_" & Me.hdfNumIden.Value & abrRegisAtencion & DateTime.Now.ToString("yyyyMMdd") & ".pdf"
                    resultadoArchivo = azureFile.SubirArchivoAzureForm("860015536", Me.txtNumIdentificacion.Text, nomArcRegisAtencion, Me.fileRegisAtencion.FileContent, Me.hdfNumRadWeb.Value)
                    datoResumAten = "S"
                End If
                If Me.hdfRegCivNac.Value = "N" And resultadoArchivo <> False Then
                    nomArcRegisCivil = Me.hdfNumRadWeb.Value & "_" & Me.hdfNumIden.Value & abrRegisCivil & DateTime.Now.ToString("yyyyMMdd") & ".pdf"
                    resultadoArchivo = azureFile.SubirArchivoAzureForm("860015536", Me.txtNumIdentificacion.Text, nomArcRegisCivil, Me.fileRegisCivil.FileContent, Me.hdfNumRadWeb.Value)
                    datoRegCivNac = "S"
                End If

                If Me.hdfFotoCedul.Value = "N" And resultadoArchivo <> False Then
                    nomArcCedula = Me.hdfNumRadWeb.Value & "_" & Me.hdfNumIden.Value & abrCedula & DateTime.Now.ToString("yyyyMMdd") & ".pdf"
                    resultadoArchivo = azureFile.SubirArchivoAzureForm("860015536", Me.txtNumIdentificacion.Text, nomArcCedula, Me.fileFotoCedula.FileContent, Me.hdfNumRadWeb.Value)
                    datoFotoCedul = "S"
                End If

            ElseIf Me.hdfTipoConting.Value = "6" Then

                If Me.hdfIncapMedMad.Value = "N" And resultadoArchivo <> False Then
                    nomArcIncapMedica = Me.hdfNumRadWeb.Value & "_" & Me.hdfNumIden.Value & abrIncapMedica & DateTime.Now.ToString("yyyyMMdd") & ".pdf"
                    resultadoArchivo = azureFile.SubirArchivoAzureForm("860015536", Me.txtNumIdentificacion.Text, nomArcIncapMedica, Me.fileIncapMedicaMadre.FileContent, Me.hdfNumRadWeb.Value)
                    datoIncapMedMad = "S"
                End If

                If Me.hdfRegCivNac.Value = "N" And resultadoArchivo <> False Then
                    nomArcRegisCivil = Me.hdfNumRadWeb.Value & "_" & Me.hdfNumIden.Value & abrRegisCivil & DateTime.Now.ToString("yyyyMMdd") & ".pdf"
                    resultadoArchivo = azureFile.SubirArchivoAzureForm("860015536", Me.txtNumIdentificacion.Text, nomArcRegisCivil, Me.fileRegisCivil.FileContent, Me.hdfNumRadWeb.Value)
                    datoRegCivNac = "S"
                End If

                If Me.hdfFotoCedul.Value = "N" And resultadoArchivo <> False Then
                    nomArcCedula = Me.hdfNumRadWeb.Value & "_" & Me.hdfNumIden.Value & abrCedula & DateTime.Now.ToString("yyyyMMdd") & ".pdf"
                    resultadoArchivo = azureFile.SubirArchivoAzureForm("860015536", Me.txtNumIdentificacion.Text, nomArcCedula, Me.fileFotoCedula.FileContent, Me.hdfNumRadWeb.Value)
                    datoFotoCedul = "S"
                End If

            End If

            If resultadoArchivo Then

                Dim fechaHoraActual As DateTime = DateTime.Now
                Dim fechaActual As Date = fechaHoraActual.Date

                Dim fecIniIncap As String = CDate(Me.hdfFecInicio.Value).ToString("yyyy-MM-dd")
                Dim fecFinIncap As String = CDate(Me.hdfFecFinal.Value).ToString("yyyy-MM-dd")
                Dim queryBase As String = "UPDATE " & database & "..RADICACIONES_FORMULARIOS SET FEC_RADICACION_SIST = '" & fechaActual.ToString("yyyy-MM-dd") & "' "
                Dim queryBaseWhere As String = "WHERE NUMERO_IDENTIFICACION = '" & Me.hdfNumIden.Value & "' AND NUM_RADICACION_WEB = '" & Me.hdfNumRadWeb.Value & "'"
                Dim comaAntes As Boolean = False

                If datoIncapMed = "S" Then
                    queryBase = queryBase & ",DOC_INCAP_MEDICA = 'S' "
                    comaAntes = True
                End If

                If datoResumAten = "S" Then
                    queryBase = queryBase & ",DOC_RESUMEN_ATENCION = 'S' "
                    comaAntes = True
                End If

                If datoFotoCedul = "S" Then
                    queryBase = queryBase & ",DOC_FOTO_CEDULA = 'S' "
                    comaAntes = True
                End If

                If datoRegCivNac = "S" Then
                    queryBase = queryBase & ",DOC_REG_CIV_NACIMIENTO = 'S' "
                    comaAntes = True
                End If

                If datoIncapMedMad = "S" Then
                    queryBase = queryBase & ",DOC_INCAP_MEDICA_MADRE = 'S' "
                    comaAntes = True
                End If

                If datoFurips = "S" Then
                    queryBase = queryBase & ",DOC_FURIPS = 'S' "
                    comaAntes = True
                End If

                If comaAntes Then
                    queryBase = queryBase & queryBaseWhere
                    cls.Ejecutar(queryBase)
                End If

                correo.enviarCorreoHusiOutlook(Me.hdfCorreo.Value, "", Me.hdfNombre.Value, fecIniIncap, fecFinIncap, "adjuntosAdicionales", Me.hdfNumRadWeb.Value, Me.hdffecRadSis.Value, Me.hdfNumIden.Value, Me.hdfDiasIncap.Value, "", "")

                Response.Redirect("~/MensajeRadicacion.aspx?numRadWeb=" & Me.hdfNumRadWeb.Value & "&fecIniIncapRadi=" & fecIniIncap & "&fecFinIncapRadi=" & fecFinIncap & "&tipo=adjuntosAdicionales", False)

            ElseIf resultadoArchivo = False Then
                'MENSAJE DE QUE NO SE LOGRO CARGAR NINGÚN ARCHIVO
            End If


        Catch ex As Exception

        End Try
    End Sub

    Private Sub ocultarMensajesEnviar()
        Try
            Me.lblMenEnviar.Text = ""
            Me.lblMenEnviar.Visible = False
        Catch ex As Exception

        End Try
    End Sub

    Private Sub ocultarMensajesConsulta()
        Try
            Me.lblMenConsulta.Text = ""
            Me.lblMenConsulta.Visible = False
        Catch ex As Exception

        End Try
    End Sub

    Private Sub ocultarPanelConsulta()
        Try
            Me.pnlConsulta.Visible = False
        Catch ex As Exception

        End Try
    End Sub

#End Region

End Class