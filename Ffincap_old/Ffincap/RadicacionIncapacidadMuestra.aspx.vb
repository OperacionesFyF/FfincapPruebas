Imports System.IO

Public Class RadicacionIncapacidadMuestra
    Inherits System.Web.UI.Page

#Region "Propiedades Forma"

    Dim cls As New clsDatos
    Dim sql As String
    Dim ds As DataSet
    Dim azureFile As New AzureFile
    Dim correo As New Correo
    Dim database As String = ConfigurationManager.ConnectionStrings("database").ConnectionString

#End Region

    Protected Sub Page_Load(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.Load

    End Sub

#Region "Acciones objetos"

    Protected Sub btnConsultar_Click(ByVal sender As Object, ByVal e As EventArgs) Handles btnConsultar.Click

        Try

            Dim nombre As String

            sql = "SELECT APELLIDOS_NOMBRES FROM " & database & "..EMPLEADOS_FORM " &
                    " WHERE NUMERO_IDENTIFICACION = '" & Me.txtNumIdentificacion.Text.Trim() & "'" &
                    " AND NIT_EMPRESA = '860015536' AND ACTIVO = '1'"
            ds = cls.CrearDS(sql)

            If ds.Tables(0).Rows.Count = 0 Then
                Me.lblMenConsulta.Text = "El número de identificación " & Me.txtNumIdentificacion.Text & ", no se encuentra en nuestra base de datos, por favor comuníquese con la oficina de Gestión Humana."
                Me.lblMenConsulta.Visible = True
            Else
                nombre = ds.Tables(0).Rows(0).Item("APELLIDOS_NOMBRES").ToString()

                sql = "SELECT NOMBRE_INSTITUCION " &
                   " FROM " & database & "..EPSS_MEDPRE_FORM WHERE TIPO_INSTITUCION = 'EPS' " &
                   " ORDER BY CASE WHEN NOMBRE_INSTITUCION = 'Sin definir' THEN 0 ELSE 1 END"
                ds = cls.CrearDS(sql)
                Me.ddlEps.DataSource = ds
                Me.ddlEps.DataTextField = "NOMBRE_INSTITUCION"
                Me.ddlEps.DataBind()
                Me.txtNumIdentificacion.Enabled = False
                Me.txtNombre.Text = nombre
                Me.lblNombre.Visible = True
                Me.txtNombre.Visible = True
                Me.pnlMayor.Visible = True
                Me.mitFilaTipoEntidad.Visible = True
                Me.pnlConsulta.Visible = False
            End If
        Catch ex As Exception
        End Try
    End Sub

    Protected Sub btnEnviar_Click(ByVal sender As Object, ByVal e As EventArgs) Handles btnEnviar.Click
        Try
            Dim numRadWeb As String
            Dim nitEmpresa As String
            Dim diasIncapacidad As String
            Dim origenEnfermedad As String
            Dim tipoContingencia As String
            Dim tipoAtencion As String
            Dim tramite As String
            Dim fecCausacion As Date
            Dim eps As String
            Dim finalDocumentos As New List(Of String)
            Dim fechaInicio As DateTime
            Dim fechaFinal As DateTime
            Dim fechaIngresada As Date
            Dim fechaHoraActual As DateTime = DateTime.Now
            Dim fechaActual As Date = fechaHoraActual.Date
            Dim nombre As String
            Dim correoJefe As String
            Dim fecIniIncapRadi As String
            Dim fecFinIncapRadi As String
            Dim diasIncapRadi As String
            If Date.TryParse(Me.txtFecFinal.Text.ToString(), fechaIngresada) Then
                If fechaIngresada.Month = "2" Then
                    Dim primerDiaDelMes As Date = New Date(fechaIngresada.Year, fechaIngresada.Month, 1)
                    Dim ultimoDiaDelMes As Date = primerDiaDelMes.AddMonths(1).AddDays(-1)
                    fecCausacion = ultimoDiaDelMes.AddDays(-1)
                Else
                    fecCausacion = New Date(fechaIngresada.Year, fechaIngresada.Month, 30)
                End If
            Else
                Debug.WriteLine("La fecha ingresada no es válida.")
            End If

            If DateTime.TryParse(Me.txtFecInicia.Text, fechaInicio) AndAlso DateTime.TryParse(Me.txtFecFinal.Text, fechaFinal) Then
                Dim diferencia As TimeSpan = fechaFinal - fechaInicio
                Dim diferenciaEnDias As Integer = diferencia.Days + 1
                diasIncapacidad = diferenciaEnDias.ToString()
            Else
                Debug.WriteLine("No se lograron convertir las fechas")
                diasIncapacidad = "0"
            End If

            sql = "SELECT NIT_EMPRESA,APELLIDOS_NOMBRES,EMAIL_JEFE FROM " & database & "..EMPLEADOS_FORM" &
                    " WHERE NUMERO_IDENTIFICACION = '" & Me.txtNumIdentificacion.Text & "'"
            ds = cls.CrearDS(sql)
            nitEmpresa = ds.Tables(0).Rows(0)("NIT_EMPRESA").ToString()
            nombre = ds.Tables(0).Rows(0)("APELLIDOS_NOMBRES").ToString()
            correoJefe = ds.Tables(0).Rows(0)("EMAIL_JEFE").ToString()
            sql = "SELECT CODIGO FROM " & database & "..EPSS_MEDPRE_FORM" &
                    " WHERE NOMBRE_INSTITUCION = '" & Me.ddlEps.SelectedValue & "'"
            ds = cls.CrearDS(sql)
            eps = ds.Tables(0).Rows(0)("CODIGO").ToString()
            If Me.checkIncapacidad.Checked And Me.checkLicenMaternidad.Checked = "False" And Me.checkLicenPaternidad.Checked = "False" Then
                tipoAtencion = "1"
                tramite = "1"
                origenEnfermedad = "0"
                tipoContingencia = "0"
            ElseIf Me.checkIncapacidad.Checked = "False" And Me.checkLicenMaternidad.Checked And Me.checkLicenPaternidad.Checked = "False" Then
                origenEnfermedad = "1"
                tipoContingencia = "5"
                tipoAtencion = "1"
                tramite = "2"
            ElseIf Me.checkIncapacidad.Checked = "False" And Me.checkLicenMaternidad.Checked = "False" And Me.checkLicenPaternidad.Checked Then
                origenEnfermedad = "1"
                tipoContingencia = "6"
                tipoAtencion = "1"
                tramite = "3"
            Else
                Debug.WriteLine("Genero error")
            End If

            sql = "INSERT INTO " & database & "..RADICACIONES_FORMULARIOS (ORIGEN_FORMULARIO,NIT,NUMERO_IDENTIFICACION,FECHA_FF,FECHA_RECEP_EMPRESA,FECHA_INICIA_INCAP,FECHA_FINAL_INCAP,FECHA_CAUSACION,DIAS_INCAPACIDAD,DIAGNOSTICO,CODEPS,ORIGEN_ENFERMEDAD,TIPO_CONTINGENCIA,TIPO_ATENCION,TRAMITE,OBSERVACION,TOTAL_DOC_ENTREGADOS,DOCUMENTO_ANEXO) " &
                    " VALUES " &
                    " ('FORM_HUSI', '" & nitEmpresa & "', '" & Me.txtNumIdentificacion.Text & "', 
            '" & fechaActual.ToString("yyyy-MM-dd") & "', '" & fechaActual.ToString("yyyy-MM-dd") & "', 
            '" & Me.txtFecInicia.Text & "', '" & Me.txtFecFinal.Text & "', 
            '" & fecCausacion.ToString("yyyy-MM-dd") & "', '" & diasIncapacidad & "', 
            '" & Me.txtDiagnostico.Text & "', '" & eps & "', 
            '" & origenEnfermedad & "', '" & tipoContingencia & "', 
            '" & tipoAtencion & "', '" & tramite & "', 'nada', 
            '" & "1" & "', '" & "1" & "') ; "
            cls.Ejecutar(sql)

            sql = "SELECT MAX(NUM_RADICACION_WEB) AS NUM_RADICACION_WEB, FECHA_INICIA_INCAP, FECHA_FINAL_INCAP, DIAS_INCAPACIDAD FROM " & database & "..RADICACIONES_FORMULARIOS" &
                    " WHERE NUMERO_IDENTIFICACION = '" & Me.txtNumIdentificacion.Text & "'" &
                    " AND FECHA_INICIA_INCAP = '" & Me.txtFecInicia.Text & "'" &
                    " AND FECHA_FINAL_INCAP = '" & Me.txtFecFinal.Text & "' GROUP BY NUM_RADICACION_WEB, FECHA_INICIA_INCAP, FECHA_FINAL_INCAP, DIAS_INCAPACIDAD "
            ds = cls.CrearDS(sql)
            numRadWeb = ds.Tables(0).Rows(0)("NUM_RADICACION_WEB").ToString()
            fecIniIncapRadi = CDate(ds.Tables(0).Rows(0).Item("FECHA_INICIA_INCAP")).ToString("yyyy-MM-dd")
            fecFinIncapRadi = CDate(ds.Tables(0).Rows(0).Item("FECHA_FINAL_INCAP")).ToString("yyyy-MM-dd")
            diasIncapRadi = ds.Tables(0).Rows(0)("DIAS_INCAPACIDAD").ToString()
            Dim nomArcIncapMedica As String
            Dim nomArcRegisAtencion As String
            Dim nomArcCedula As String
            Dim nomArcRegisCivil As String
            Dim nomArcFurip As String
            Dim abrIncapMedica As String = "_IncMed_"
            Dim abrRegisAtencion As String = "_RegAten_"
            Dim abrCedula As String = "_Cedula_"
            Dim abrRegisCivil As String = "_RegCivil_"
            Dim abrFurip As String = "_Furip_"
            Dim resultadoArchivo As Boolean
            If Me.checkIncapacidad.Checked And Not Me.checkAcciTransitoSi.Checked Then
                If Me.ddlEps.SelectedValue = "Eps sura" Or Me.ddlEps.SelectedValue = "Nueva eps" Or Me.ddlEps.SelectedValue = "Caja de compensacion familiar  cajacopi atlantico" Then
                    If Me.fileIncapMedica.HasFile And Me.fileFotoCedula.HasFile And Me.fileRegisAtencion.HasFile Then
                        Debug.WriteLine("se reconocen los tres archivos")
                        nomArcIncapMedica = Me.txtNumIdentificacion.Text & abrIncapMedica & DateTime.Now.ToString("yyyyMMdd") & ".pdf"
                        nomArcCedula = Me.txtNumIdentificacion.Text & abrCedula & DateTime.Now.ToString("yyyyMMdd") & ".pdf"
                        nomArcRegisAtencion = Me.txtNumIdentificacion.Text & abrRegisAtencion & DateTime.Now.ToString("yyyyMMdd") & ".pdf"
                        resultadoArchivo = azureFile.SubirArchivoAzure("860015536", Me.txtNumIdentificacion.Text, nomArcIncapMedica, Me.fileIncapMedica.FileContent)
                        resultadoArchivo = azureFile.SubirArchivoAzure("860015536", Me.txtNumIdentificacion.Text, nomArcCedula, Me.fileFotoCedula.FileContent)
                        resultadoArchivo = azureFile.SubirArchivoAzure("860015536", Me.txtNumIdentificacion.Text, nomArcRegisAtencion, Me.fileRegisAtencion.FileContent)
                    ElseIf Not Me.fileIncapMedica.HasFile Or Not Me.fileFotoCedula.HasFile Or Not Me.fileRegisAtencion.HasFile Then
                        Debug.WriteLine("Alguno de los archivos solicitados no tiene fue cargado")

                    Else
                        Debug.WriteLine("genero error en los ifs de los archivos")
                    End If
                Else
                    If Me.fileIncapMedica.HasFile And Me.fileFotoCedula.HasFile Then
                        Debug.WriteLine("se reconocen los dos archivos")
                        nomArcIncapMedica = Me.txtNumIdentificacion.Text & abrIncapMedica & DateTime.Now.ToString("yyyyMMdd") & ".pdf"
                        nomArcCedula = Me.txtNumIdentificacion.Text & abrCedula & DateTime.Now.ToString("yyyyMMdd") & ".pdf"
                        resultadoArchivo = azureFile.SubirArchivoAzure("860015536", Me.txtNumIdentificacion.Text, nomArcIncapMedica, Me.fileIncapMedica.FileContent)
                        resultadoArchivo = azureFile.SubirArchivoAzure("860015536", Me.txtNumIdentificacion.Text, nomArcCedula, Me.fileFotoCedula.FileContent)
                    ElseIf Not Me.fileIncapMedica.HasFile Or Not Me.fileFotoCedula.HasFile Then
                        Debug.WriteLine("Alguno de los archivos solicitados no tiene fue cargado")

                    Else
                        Debug.WriteLine("genero error en los ifs de los archivos")
                    End If
                End If
            ElseIf Me.checkIncapacidad.Checked And Me.checkAcciTransitoSi.Checked Then
                If Me.fileIncapMedica.HasFile And Me.fileFotoCedula.HasFile And Me.fileRegisAtencion.HasFile And Me.fileFurip.HasFile Then
                    Debug.WriteLine("se reconocen los tres archivos")
                    nomArcIncapMedica = Me.txtNumIdentificacion.Text & abrIncapMedica & DateTime.Now.ToString("yyyyMMdd") & ".pdf"
                    nomArcCedula = Me.txtNumIdentificacion.Text & abrCedula & DateTime.Now.ToString("yyyyMMdd") & ".pdf"
                    nomArcRegisAtencion = Me.txtNumIdentificacion.Text & abrRegisAtencion & DateTime.Now.ToString("yyyyMMdd") & ".pdf"
                    nomArcFurip = Me.txtNumIdentificacion.Text & abrFurip & DateTime.Now.ToString("yyyyMMdd") & ".pdf"
                    resultadoArchivo = azureFile.SubirArchivoAzure("860015536", Me.txtNumIdentificacion.Text, nomArcIncapMedica, Me.fileIncapMedica.FileContent)
                    resultadoArchivo = azureFile.SubirArchivoAzure("860015536", Me.txtNumIdentificacion.Text, nomArcCedula, Me.fileFotoCedula.FileContent)
                    resultadoArchivo = azureFile.SubirArchivoAzure("860015536", Me.txtNumIdentificacion.Text, nomArcRegisAtencion, Me.fileRegisAtencion.FileContent)
                    resultadoArchivo = azureFile.SubirArchivoAzure("860015536", Me.txtNumIdentificacion.Text, nomArcFurip, Me.fileFurip.FileContent)
                ElseIf Not Me.fileIncapMedica.HasFile Or Not Me.fileFotoCedula.HasFile Or Not Me.fileRegisAtencion.HasFile Then
                    Debug.WriteLine("Alguno de los archivos solicitados no tiene fue cargado")

                Else
                    Debug.WriteLine("genero error en los ifs de los archivos")
                End If
            ElseIf Me.checkLicenMaternidad.Checked Then
                If Me.fileIncapMedica.HasFile And Me.fileRegisAtencion.HasFile And Me.fileFotoCedula.HasFile And Me.fileRegisCivil.HasFile Then
                    Debug.WriteLine("se reconocen los cuatro archivos")
                    nomArcIncapMedica = Me.txtNumIdentificacion.Text & abrIncapMedica & DateTime.Now.ToString("yyyyMMdd") & ".pdf"
                    nomArcCedula = Me.txtNumIdentificacion.Text & abrCedula & DateTime.Now.ToString("yyyyMMdd") & ".pdf"
                    nomArcRegisAtencion = Me.txtNumIdentificacion.Text & abrRegisAtencion & DateTime.Now.ToString("yyyyMMdd") & ".pdf"
                    nomArcRegisCivil = Me.txtNumIdentificacion.Text & abrRegisCivil & DateTime.Now.ToString("yyyyMMdd") & ".pdf"
                    resultadoArchivo = azureFile.SubirArchivoAzure("860015536", Me.txtNumIdentificacion.Text, nomArcIncapMedica, Me.fileIncapMedica.FileContent)
                    resultadoArchivo = azureFile.SubirArchivoAzure("860015536", Me.txtNumIdentificacion.Text, nomArcCedula, Me.fileFotoCedula.FileContent)
                    resultadoArchivo = azureFile.SubirArchivoAzure("860015536", Me.txtNumIdentificacion.Text, nomArcRegisAtencion, Me.fileRegisAtencion.FileContent)
                    resultadoArchivo = azureFile.SubirArchivoAzure("860015536", Me.txtNumIdentificacion.Text, nomArcRegisCivil, Me.fileRegisCivil.FileContent)

                ElseIf Not Me.fileIncapMedica.HasFile Or Not Me.fileRegisAtencion.HasFile Or Not Me.fileFotoCedula.HasFile Or Not Me.fileRegisCivil.HasFile Then
                    Debug.WriteLine("Alguno de los archivos solicitados no tiene fue cargado")

                Else
                    Debug.WriteLine("genero error en los ifs de los archivos")
                End If
            ElseIf Me.checkLicenPaternidad.Checked Then
                If Me.fileRegisCivil.HasFile And Me.fileFotoCedula.HasFile Then
                    Debug.WriteLine("se reconocen los dos archivos")
                    nomArcCedula = Me.txtNumIdentificacion.Text & abrCedula & DateTime.Now.ToString("yyyyMMdd") & ".pdf"
                    nomArcRegisCivil = Me.txtNumIdentificacion.Text & abrRegisCivil & DateTime.Now.ToString("yyyyMMdd") & ".pdf"
                    resultadoArchivo = azureFile.SubirArchivoAzure("860015536", Me.txtNumIdentificacion.Text, nomArcCedula, Me.fileFotoCedula.FileContent)
                    resultadoArchivo = azureFile.SubirArchivoAzure("860015536", Me.txtNumIdentificacion.Text, nomArcRegisCivil, Me.fileRegisCivil.FileContent)
                ElseIf Not Me.fileRegisCivil.HasFile Or Not Me.fileFotoCedula.HasFile Then
                    Debug.WriteLine("Alguno de los archivos solicitados no tiene fue cargado")

                Else
                    Debug.WriteLine("genero error en los ifs de los archivos")
                End If
            Else
                Debug.WriteLine("Genero error en los ifs de archivos")
            End If

            correo.EnviarCorreo(correoJefe, nombre, Me.txtFecInicia.Text, Me.txtFecFinal.Text)

            Response.Redirect("~/MensajeRadicacionMuestra.aspx?numRadWeb=" & numRadWeb & "&fecIniIncapRadi=" & fecIniIncapRadi & "&fecFinIncapRadi=" & fecFinIncapRadi & "&diasIncapRadi=" & diasIncapRadi, False)
            'Response.Redirect("~/MensajeRadicacion.aspx?numRadWeb=" & numRadWeb, False)
        Catch ex As Exception
            Debug.WriteLine(ex)
        End Try
    End Sub

    Private Function ObtenerArchivoStream() As Stream

        Return Me.fileFotoCedula.FileContent
        Return Nothing
    End Function


#End Region

End Class