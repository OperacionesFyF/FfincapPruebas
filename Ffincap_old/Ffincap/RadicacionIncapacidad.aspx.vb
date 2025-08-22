Imports System.Data.SqlClient
Imports System.IO
Imports Microsoft.SqlServer.Server

Public Class RadicacionIncapacidad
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

    Protected Sub Page_Load(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.Load

        Try
            'azureFile.DescargarArchivoAzure("carpetaTemporalForm/860015536/1000002736", "1000002736_RegAten_20230922.pdf", "C:/Users/admin/Downloads")
            'Debug.WriteLine("descarga")


            'azureFile.DescargarYUnirArchivosAzure("carpetaTemporalForm/860015536/1000002736", "C:/Users/admin/Downloads/archivosAUnir", "C:/Users/admin/Downloads/archivosAUnir/ArchivoCombinado.pdf")
            'Debug.WriteLine("descarga")

            Me.errorValidacion.Text = ""
            Me.errorValidacion.Visible = False

        Catch ex As Exception
            Debug.WriteLine("genero error en la descarga")
        End Try

        'Try

        'azureFile.MostrarTodosArchivos()
        'Dim directorioExiste As Boolean = azureFile.ExisteDirectorio("carpetaTemporalForm/860015536/1000118215")
        'Debug.WriteLine("directorioExiste: " & directorioExiste)
        'Dim pdfExiste As Boolean = azureFile.ExisteArchivoPDF("carpetaTemporalForm/860015536/1000002736", "1000002736_IncMed_20230922.pdf")
        'Debug.WriteLine("pdfExiste: " & pdfExiste)
        'pdfExiste = azureFile.ExisteArchivoPDF("carpetaTemporalForm/860015536/1000002736", "1000002736_Cedula_20230922.pdf")
        'Debug.WriteLine("pdfExiste: " & pdfExiste)
        'Dim pdfExiste As Boolean = azureFile.ExisteArchivoPDF("carpetaTemporalForm/860015536/1000002736", "1000002736_RegAten_20230922.pdf")
        'Debug.WriteLine("pdfExiste: " & pdfExiste)
        'pdfExiste = azureFile.ExisteArchivoPDF("carpetaTemporalForm/860015536/1000002736", "1000002736_Furip_20230922.pdf")
        'Debug.WriteLine("pdfExiste: " & pdfExiste)

        'Catch ex As Exception

        'End Try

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

                'sql = "SELECT NOMBRE_INSTITUCION " &
                '    " FROM " & database & "..EPSS_MEDPRE_FORM WHERE TIPO_INSTITUCION = 'PRE' " &
                '    " ORDER BY CASE WHEN NOMBRE_INSTITUCION = 'Sin definir' THEN 0 ELSE 1 END"
                'ds = cls.CrearDS(sql)
                'Me.ddlMedPre.DataSource = ds
                'Me.ddlMedPre.DataTextField = "NOMBRE_INSTITUCION"
                'Me.ddlMedPre.DataBind()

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
            'Me.btnEnviar.Visible = False
            Me.errorValidacion.Text = ""
            Me.errorValidacion.Visible = False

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
            Dim fechaHoraActual As DateTime = DateTime.Now
            Dim fechaActual As Date = fechaHoraActual.Date
            Dim nombre As String
            Dim correoEmpleado As String
            Dim correoJefe As String
            Dim archivosComple As Boolean = False
            Dim fecIniIncapRadi As String
            Dim fecFinIncapRadi As String
            Dim diasIncapRadi As String
            Dim fecRadSis As String
            Dim numIdenti As String
            Dim docIncap As String = "N"
            Dim docResumAten As String = "N"
            Dim docFotoCed As String = "N"
            Dim docRegCivNac As String = "N"
            Dim docIncapMadre As String = "N"
            Dim docFurips As String = "N"

            Debug.WriteLine("ingreso a la validación del back")

            If Me.txtNumIdentificacion.Text.ToString().Trim() = "" Then
                Me.errorValidacion.Text = "El número de identificación esta vacio, por favor diligencielo."
                Me.errorValidacion.Visible = True
            ElseIf Me.checkTipoEntidadEps.Checked = "False" And Me.checkTipoEntidadPre.Checked = "False" Then
                Me.errorValidacion.Text = "El tipo de entidad esta sin seleccionar, por favor seleccionelo."
                Me.errorValidacion.Visible = True
            ElseIf Me.ddlEps.SelectedValue = "" Or Me.ddlEps.SelectedValue = "Sin definir" Then
                Me.errorValidacion.Text = "No ha seleccionado la EPS / Medicina prepagada."
                Me.errorValidacion.Visible = True
            ElseIf Me.ddlEps.SelectedValue = "Otra eps que no está en el listado" And Me.txtEps.Text.ToString().Trim() = "" Then
                Me.errorValidacion.Text = "No ha diligenciado la EPS / Medicina prepagada que no esta en el listado, por favor diligencielo."
                Me.errorValidacion.Visible = True
            ElseIf Me.checkIncapacidad.Checked = "False" And Me.checkLicenMaternidad.Checked = "False" And Me.checkLicenPaternidad.Checked = "False" Then
                Me.errorValidacion.Text = "No ha seleccionado el trámite a realizar, por favor seleccionelo."
                Me.errorValidacion.Visible = True
            ElseIf Me.checkIncapacidad.Checked And Me.checkAcciTransitoSi.Checked = "False" And Me.checkAcciTransitoNo.Checked = "False" Then
                Me.errorValidacion.Text = "No ha seleccionado la respuesta sobre la pregunta del accidente de transito, por favor seleccionelo."
                Me.errorValidacion.Visible = True
            ElseIf Me.txtFecInicia.Text = "" Then
                Me.errorValidacion.Text = "No ha diligenciado la fecha que inicia la incapacidad, por favor diligenciela."
                Me.errorValidacion.Visible = True
            ElseIf Me.txtFecFinal.Text = "" Then
                Me.errorValidacion.Text = "No ha diligenciado la fecha que finaliza la incapacidad, por favor diligenciela."
                Me.errorValidacion.Visible = True
            ElseIf Not Me.fileIncapMedica.HasFile Then
                Me.errorValidacion.Text = "No ha adjuntado el archivo PDF de la incapacidad / licencia médica, por favor adjuntelo."
                Me.errorValidacion.Visible = True
            ElseIf Me.checkLicenMaternidad.Checked And Not Me.fileRegisAtencion.HasFile Then
                Me.errorValidacion.Text = "No ha adjuntado el archivo PDF del resumén de atención, por favor adjuntelo."
                Me.errorValidacion.Visible = True
            Else

                'If Date.TryParse(Me.txtFecFinal.Text.ToString(), fechaActual) Then
                '    If fechaActual.Month = "2" Then
                '        Dim primerDiaDelMes As Date = New Date(fechaActual.Year, fechaActual.Month, 1)
                '        Dim ultimoDiaDelMes As Date = primerDiaDelMes.AddMonths(1).AddDays(-1)
                '        fecCausacion = ultimoDiaDelMes.AddDays(-1)
                '    Else
                '        fecCausacion = New Date(fechaActual.Year, fechaActual.Month, 30)
                '    End If
                'Else
                '    Debug.WriteLine("La fecha ingresada no es válida.")
                'End If

                If DateTime.TryParse(Me.txtFecInicia.Text, fechaInicio) AndAlso DateTime.TryParse(Me.txtFecFinal.Text, fechaFinal) Then
                    Dim diferencia As TimeSpan = fechaFinal - fechaInicio
                    Dim diferenciaEnDias As Integer = diferencia.Days + 1
                    diasIncapacidad = diferenciaEnDias.ToString()
                Else
                    Debug.WriteLine("No se lograron convertir las fechas")
                End If

                If Date.TryParse(Me.txtFecFinal.Text.ToString(), fecCausacion) Then
                    If fecCausacion.Month = "2" Then
                        Dim primerDiaDelMes As Date = New Date(fecCausacion.Year, fecCausacion.Month, 1)
                        Dim ultimoDiaDelMes As Date = primerDiaDelMes.AddMonths(1).AddDays(-1)
                        fecCausacion = ultimoDiaDelMes.AddDays(-1)
                    Else
                        fecCausacion = New Date(fecCausacion.Year, fecCausacion.Month, 30)
                    End If
                Else
                    Debug.WriteLine("La fecha ingresada no es válida.")
                End If

                sql = "SELECT COUNT(*) AS CANTIDAD FROM " & database & "..RADICACIONES_FORMULARIOS " &
                        "WHERE NUMERO_IDENTIFICACION = '" & Me.txtNumIdentificacion.Text.ToString().Trim() & "' AND " &
                        "FECHA_INICIA_INCAP = '" & Me.txtFecInicia.Text & "' AND " &
                        "FECHA_FINAL_INCAP = '" & Me.txtFecFinal.Text & "' AND " &
                        "NIT = '860015536'"
                ds = cls.CrearDS(sql)

                If Integer.Parse(ds.Tables(0).Rows(0)("CANTIDAD").ToString()) > 0 Then

                    sql = "SELECT MAX(NUM_RADICACION_WEB) AS NUM_RADICACION_WEB, FECHA_INICIA_INCAP, FECHA_FINAL_INCAP, DIAS_INCAPACIDAD, FEC_RADICACION_SIST FROM " & database & "..RADICACIONES_FORMULARIOS " &
                        "WHERE NUMERO_IDENTIFICACION = '" & Me.txtNumIdentificacion.Text.ToString().Trim() & "' AND " &
                        "FECHA_INICIA_INCAP = '" & Me.txtFecInicia.Text & "' AND " &
                        "FECHA_FINAL_INCAP = '" & Me.txtFecFinal.Text & "' AND " &
                        "NIT = '860015536' " &
                        "GROUP BY NUM_RADICACION_WEB, FECHA_INICIA_INCAP, FECHA_FINAL_INCAP, DIAS_INCAPACIDAD, FEC_RADICACION_SIST"
                    ds = cls.CrearDS(sql)

                    Me.errorValidacion.Visible = True
                    Me.errorValidacion.Text = "La incapacidad que inicia desde el día " & CDate(ds.Tables(0).Rows(0)("FECHA_INICIA_INCAP")).ToString("yyyy-MM-dd") &
                        " hasta el día " & CDate(ds.Tables(0).Rows(0)("FECHA_FINAL_INCAP")).ToString("yyyy-MM-dd") & ", con " &
                        ds.Tables(0).Rows(0)("DIAS_INCAPACIDAD") & " días de incapacidad, ya fue registrada con el número de formulario web " &
                        ds.Tables(0).Rows(0)("NUM_RADICACION_WEB") & "."

                Else

                    sql = "SELECT NIT_EMPRESA,APELLIDOS_NOMBRES,IDENTIFICACION_JEFE,EMAIL FROM " & database & "..EMPLEADOS_FORM" &
                        " WHERE NUMERO_IDENTIFICACION = '" & Me.txtNumIdentificacion.Text & "'"
                    ds = cls.CrearDS(sql)
                    nitEmpresa = ds.Tables(0).Rows(0)("NIT_EMPRESA").ToString()
                    nombre = ds.Tables(0).Rows(0)("APELLIDOS_NOMBRES").ToString()
                    correoEmpleado = ds.Tables(0).Rows(0)("EMAIL").ToString()

                    sql = "SELECT EMAIL FROM " & database & "..EMPLEADOS_FORM" &
                            " WHERE NUMERO_IDENTIFICACION = '" & ds.Tables(0).Rows(0)("IDENTIFICACION_JEFE").ToString() & "'"
                    dsDos = cls.CrearDS(sql)
                    correoJefe = dsDos.Tables(0).Rows(0)("EMAIL").ToString()

                    sql = "SELECT CODIGO FROM " & database & "..EPSS_MEDPRE_FORM" &
                            " WHERE NOMBRE_INSTITUCION = '" & Me.ddlEps.SelectedValue & "'"
                    ds = cls.CrearDS(sql)
                    eps = ds.Tables(0).Rows(0)("CODIGO").ToString()

                    If Me.checkIncapacidad.Checked And Me.checkLicenMaternidad.Checked = "False" And Me.checkLicenPaternidad.Checked = "False" Then
                        tipoAtencion = "1"
                        tramite = "1"
                        origenEnfermedad = "0"
                        tipoContingencia = "0"

                        If Me.checkAcciTransitoSi.Checked And Me.checkAcciTransitoNo.Checked = "False" Then

                            tipoContingencia = "4"

                            If Me.fileIncapMedica.HasFile Then
                                docIncap = "S"
                            Else
                                docIncap = "N"
                            End If

                            If Me.fileRegisAtencion.HasFile Then
                                docResumAten = "S"
                            Else
                                docResumAten = "N"
                            End If

                            If Me.fileFotoCedula.HasFile Then
                                docFotoCed = "S"
                            Else
                                docFotoCed = "N"
                            End If

                            If Me.fileFurip.HasFile Then
                                docFurips = "S"
                            Else
                                docFurips = "N"
                            End If

                        ElseIf Me.checkAcciTransitoSi.Checked = "False" And Me.checkAcciTransitoNo.Checked Then
                            If Me.fileRegisAtencion.HasFile Then
                                docResumAten = "S"
                            Else
                                docResumAten = "N"
                            End If

                            If Me.fileIncapMedica.HasFile Then
                                docIncap = "S"
                            Else
                                docIncap = "N"
                            End If

                            If Me.fileFotoCedula.HasFile Then
                                docFotoCed = "S"
                            Else
                                docFotoCed = "N"
                            End If

                        End If

                    ElseIf Me.checkIncapacidad.Checked = "False" And Me.checkLicenMaternidad.Checked And Me.checkLicenPaternidad.Checked = "False" Then
                        origenEnfermedad = "1"
                        tipoContingencia = "5"
                        tipoAtencion = "1"
                        tramite = "2"

                        If Me.fileIncapMedica.HasFile Then
                            docIncap = "S"
                        Else
                            docIncap = "N"
                        End If

                        If Me.fileRegisAtencion.HasFile Then
                            docResumAten = "S"
                        Else
                            docResumAten = "N"
                        End If

                        If Me.fileRegisCivil.HasFile Then
                            docRegCivNac = "S"
                        Else
                            docRegCivNac = "N"
                        End If

                        If Me.fileFotoCedula.HasFile Then
                            docFotoCed = "S"
                        Else
                            docFotoCed = "N"
                        End If

                    ElseIf Me.checkIncapacidad.Checked = "False" And Me.checkLicenMaternidad.Checked = "False" And Me.checkLicenPaternidad.Checked Then
                        origenEnfermedad = "1"
                        tipoContingencia = "6"
                        tipoAtencion = "1"
                        tramite = "3"

                        If Me.fileLicenMadre.HasFile Then
                            docIncapMadre = "S"
                        Else
                            docIncapMadre = "N"
                        End If

                        If Me.fileRegisCivil.HasFile Then
                            docRegCivNac = "S"
                        Else
                            docRegCivNac = "N"
                        End If

                        If Me.fileFotoCedula.HasFile Then
                            docFotoCed = "S"
                        Else
                            docFotoCed = "N"
                        End If

                    Else
                        Debug.WriteLine("Genero error")
                    End If

                    sql = "INSERT INTO " & database & "..RADICACIONES_FORMULARIOS (ORIGEN_FORMULARIO,NIT,NUMERO_IDENTIFICACION,FECHA_FF,FECHA_RECEP_EMPRESA,FECHA_INICIA_INCAP,FECHA_FINAL_INCAP,FECHA_CAUSACION,DIAS_INCAPACIDAD,DIAGNOSTICO,CODEPS,ORIGEN_ENFERMEDAD,TIPO_CONTINGENCIA,TIPO_ATENCION,TRAMITE,OBSERVACION,TOTAL_DOC_ENTREGADOS,DOCUMENTO_ANEXO,DOC_INCAP_MEDICA,DOC_RESUMEN_ATENCION,DOC_FOTO_CEDULA,DOC_REG_CIV_NACIMIENTO,DOC_FURIPS,DOC_INCAP_MEDICA_MADRE,FEC_RADICACION_SIST) " &
                            " VALUES " &
                            " ('FORM_HUSI', '" & nitEmpresa & "', '" & Me.txtNumIdentificacion.Text & "', 
                        '" & fechaActual.ToString("yyyy-MM-dd") & "', '" & fechaActual.ToString("yyyy-MM-dd") & "', 
                        '" & Me.txtFecInicia.Text & "', '" & Me.txtFecFinal.Text & "', 
                        '" & fecCausacion.ToString("yyyy-MM-dd") & "', '" & diasIncapacidad & "', 
                        '" & Me.txtDiagnostico.Text & "', '" & eps & "', 
                        '" & origenEnfermedad & "', '" & tipoContingencia & "', 
                        '" & tipoAtencion & "', '" & tramite & "', 'nada', 
                        '" & "1" & "', '" & "1" & "', '" & docIncap & "', '" & docResumAten & "', '" &
                            docFotoCed & "', '" & docRegCivNac & "', '" & docFurips & "', '" & docIncapMadre & "', 
                        '" & fechaActual.ToString("yyyy-MM-dd") & "') "
                    cls.Ejecutar(sql)

                    Dim logSql As String = "INSERT INTO logs (log_message, Fecha, Nivel, Usuario, Proceso, Detalle) " &
                           "VALUES ('Registro insertado en RADICACIONES_FORMULARIOS', (SYSDATETIMEOFFSET() AT TIME ZONE 'UTC' AT TIME ZONE 'SA Pacific Standard Time'), 'INFO', " &
                           "'" & Session("usuario") & "', 'InsertarFormulario', " &
                           "'NIT: " & nitEmpresa & ", NUMERO_IDENTIFICACION: " & Me.txtNumIdentificacion.Text &
                           ", FECHA_INICIA_INCAP: " & Me.txtFecInicia.Text & ", FECHA_FINAL_INCAP: " & Me.txtFecFinal.Text & "')"

                    cls.Ejecutar(logSql)

                    sql = "SELECT MAX(NUM_RADICACION_WEB) AS NUM_RADICACION_WEB, FECHA_INICIA_INCAP, FECHA_FINAL_INCAP, DIAS_INCAPACIDAD, FEC_RADICACION_SIST, NUMERO_IDENTIFICACION FROM " & database & "..RADICACIONES_FORMULARIOS" &
                            " WHERE NUMERO_IDENTIFICACION = '" & Me.txtNumIdentificacion.Text & "'" &
                            " AND FECHA_INICIA_INCAP = '" & Me.txtFecInicia.Text & "'" &
                            " AND FECHA_FINAL_INCAP = '" & Me.txtFecFinal.Text & "' GROUP BY NUM_RADICACION_WEB, FECHA_INICIA_INCAP, FECHA_FINAL_INCAP, DIAS_INCAPACIDAD, FEC_RADICACION_SIST, NUMERO_IDENTIFICACION "
                    ds = cls.CrearDS(sql)
                    numRadWeb = ds.Tables(0).Rows(0)("NUM_RADICACION_WEB").ToString()
                    fecIniIncapRadi = CDate(ds.Tables(0).Rows(0).Item("FECHA_INICIA_INCAP")).ToString("yyyy-MM-dd")
                    fecFinIncapRadi = CDate(ds.Tables(0).Rows(0).Item("FECHA_FINAL_INCAP")).ToString("yyyy-MM-dd")
                    diasIncapRadi = ds.Tables(0).Rows(0)("DIAS_INCAPACIDAD").ToString()
                    fecRadSis = CDate(ds.Tables(0).Rows(0).Item("FEC_RADICACION_SIST")).ToString("yyyy-MM-dd")
                    'fecRadSis = "2024-01-18"
                    numIdenti = ds.Tables(0).Rows(0)("NUMERO_IDENTIFICACION").ToString()

                    'Dim nomArcCedula As String = Me.txtNumIdentificacion.Text & "_CEDULA_" & DateTime.Now.ToString("yyyyMMdd") & ".pdf"
                    'Dim archivoStream As Stream = ObtenerArchivoStream()
                    'Dim resultadoArchivo As Boolean = azureFile.SubirArchivoAzure("860015536", Me.txtNumIdentificacion.Text, nomArcCedula, archivoStream)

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

                    'Archivos
                    If Me.checkIncapacidad.Checked And Not Me.checkAcciTransitoSi.Checked Then
                        If Me.fileIncapMedica.HasFile Then
                            If Me.fileIncapMedica.HasFile And Me.fileFotoCedula.HasFile And Me.fileRegisAtencion.HasFile Then
                                archivosComple = True
                            End If

                            nomArcIncapMedica = numRadWeb & "_" & Me.txtNumIdentificacion.Text & abrIncapMedica & DateTime.Now.ToString("yyyyMMdd") & ".pdf"
                            resultadoArchivo = azureFile.SubirArchivoAzureForm("860015536", Me.txtNumIdentificacion.Text, nomArcIncapMedica, Me.fileIncapMedica.FileContent, numRadWeb)

                            If Me.fileFotoCedula.HasFile Then
                                nomArcCedula = numRadWeb & "_" & Me.txtNumIdentificacion.Text & abrCedula & DateTime.Now.ToString("yyyyMMdd") & ".pdf"
                                resultadoArchivo = azureFile.SubirArchivoAzureForm("860015536", Me.txtNumIdentificacion.Text, nomArcCedula, Me.fileFotoCedula.FileContent, numRadWeb)
                            End If

                            If Me.fileRegisAtencion.HasFile Then
                                nomArcRegisAtencion = numRadWeb & "_" & Me.txtNumIdentificacion.Text & abrRegisAtencion & DateTime.Now.ToString("yyyyMMdd") & ".pdf"
                                resultadoArchivo = azureFile.SubirArchivoAzureForm("860015536", Me.txtNumIdentificacion.Text, nomArcRegisAtencion, Me.fileRegisAtencion.FileContent, numRadWeb)
                            End If

                        ElseIf Not Me.fileIncapMedica.HasFile Then
                            Me.errorValidacion.Text = "Alguno de los archivos solicitados no fue cargado, por favor adjuntelo."
                            Me.errorValidacion.Visible = True
                        Else
                            Me.errorValidacion.Text = "Genero error al cargar los archivos, por favor intentelo de nuevo."
                            Me.errorValidacion.Visible = True
                        End If

                    ElseIf Me.checkIncapacidad.Checked And Me.checkAcciTransitoSi.Checked Then
                        If Me.fileIncapMedica.HasFile Then
                            If Me.fileIncapMedica.HasFile And Me.fileFotoCedula.HasFile And Me.fileRegisAtencion.HasFile And Me.fileFurip.HasFile Then
                                archivosComple = True
                            End If

                            nomArcIncapMedica = numRadWeb & "_" & Me.txtNumIdentificacion.Text & abrIncapMedica & DateTime.Now.ToString("yyyyMMdd") & ".pdf"
                            resultadoArchivo = azureFile.SubirArchivoAzureForm("860015536", Me.txtNumIdentificacion.Text, nomArcIncapMedica, Me.fileIncapMedica.FileContent, numRadWeb)

                            If Me.fileFotoCedula.HasFile Then
                                nomArcCedula = numRadWeb & "_" & Me.txtNumIdentificacion.Text & abrCedula & DateTime.Now.ToString("yyyyMMdd") & ".pdf"
                                resultadoArchivo = azureFile.SubirArchivoAzureForm("860015536", Me.txtNumIdentificacion.Text, nomArcCedula, Me.fileFotoCedula.FileContent, numRadWeb)
                            End If

                            If Me.fileRegisAtencion.HasFile Then
                                nomArcRegisAtencion = numRadWeb & "_" & Me.txtNumIdentificacion.Text & abrRegisAtencion & DateTime.Now.ToString("yyyyMMdd") & ".pdf"
                                resultadoArchivo = azureFile.SubirArchivoAzureForm("860015536", Me.txtNumIdentificacion.Text, nomArcRegisAtencion, Me.fileRegisAtencion.FileContent, numRadWeb)
                            End If

                            If Me.fileFurip.HasFile Then
                                nomArcFurip = numRadWeb & "_" & Me.txtNumIdentificacion.Text & abrFurip & DateTime.Now.ToString("yyyyMMdd") & ".pdf"
                                resultadoArchivo = azureFile.SubirArchivoAzureForm("860015536", Me.txtNumIdentificacion.Text, nomArcFurip, Me.fileFurip.FileContent, numRadWeb)
                            End If

                        ElseIf Not Me.fileIncapMedica.HasFile Then
                            Me.errorValidacion.Text = "Alguno de los archivos solicitados no fue cargado, por favor adjuntelo."
                            Me.errorValidacion.Visible = True
                        Else
                            Me.errorValidacion.Text = "Genero error al cargar los archivos, por favor intentelo de nuevo."
                            Me.errorValidacion.Visible = True
                        End If
                    ElseIf Me.checkLicenMaternidad.Checked Then

                        If Me.fileIncapMedica.HasFile And Me.fileRegisAtencion.HasFile Then
                            If Me.fileIncapMedica.HasFile And Me.fileRegisAtencion.HasFile And Me.fileFotoCedula.HasFile And Me.fileRegisCivil.HasFile Then
                                archivosComple = True
                            End If

                            nomArcIncapMedica = numRadWeb & "_" & Me.txtNumIdentificacion.Text & abrIncapMedica & DateTime.Now.ToString("yyyyMMdd") & ".pdf"
                            resultadoArchivo = azureFile.SubirArchivoAzureForm("860015536", Me.txtNumIdentificacion.Text, nomArcIncapMedica, Me.fileIncapMedica.FileContent, numRadWeb)

                            nomArcRegisAtencion = numRadWeb & "_" & Me.txtNumIdentificacion.Text & abrRegisAtencion & DateTime.Now.ToString("yyyyMMdd") & ".pdf"
                            resultadoArchivo = azureFile.SubirArchivoAzureForm("860015536", Me.txtNumIdentificacion.Text, nomArcRegisAtencion, Me.fileRegisAtencion.FileContent, numRadWeb)

                            If Me.fileFotoCedula.HasFile Then
                                nomArcCedula = numRadWeb & "_" & Me.txtNumIdentificacion.Text & abrCedula & DateTime.Now.ToString("yyyyMMdd") & ".pdf"
                                resultadoArchivo = azureFile.SubirArchivoAzureForm("860015536", Me.txtNumIdentificacion.Text, nomArcCedula, Me.fileFotoCedula.FileContent, numRadWeb)
                            End If

                            If Me.fileRegisCivil.HasFile Then
                                nomArcRegisCivil = numRadWeb & "_" & Me.txtNumIdentificacion.Text & abrRegisCivil & DateTime.Now.ToString("yyyyMMdd") & ".pdf"
                                resultadoArchivo = azureFile.SubirArchivoAzureForm("860015536", Me.txtNumIdentificacion.Text, nomArcRegisCivil, Me.fileRegisCivil.FileContent, numRadWeb)
                            End If

                        ElseIf Not Me.fileIncapMedica.HasFile Or Not Me.fileRegisAtencion.HasFile Then
                            Me.errorValidacion.Text = "Alguno de los archivos solicitados no fue cargado, por favor adjuntelo."
                            Me.errorValidacion.Visible = True
                        Else
                            Me.errorValidacion.Text = "Genero error al cargar los archivos, por favor intentelo de nuevo."
                            Me.errorValidacion.Visible = True
                        End If
                    ElseIf Me.checkLicenPaternidad.Checked Then
                        If Me.fileRegisCivil.HasFile Then
                            If Me.fileRegisCivil.HasFile And Me.fileFotoCedula.HasFile And Me.fileLicenMadre.HasFile Then
                                archivosComple = True
                            End If

                            nomArcRegisCivil = numRadWeb & "_" & Me.txtNumIdentificacion.Text & abrRegisCivil & DateTime.Now.ToString("yyyyMMdd") & ".pdf"
                            resultadoArchivo = azureFile.SubirArchivoAzureForm("860015536", Me.txtNumIdentificacion.Text, nomArcRegisCivil, Me.fileRegisCivil.FileContent, numRadWeb)

                            If Me.fileLicenMadre.HasFile Then
                                nomArcIncapMedica = numRadWeb & "_" & Me.txtNumIdentificacion.Text & abrIncapMedica & DateTime.Now.ToString("yyyyMMdd") & ".pdf"
                                resultadoArchivo = azureFile.SubirArchivoAzureForm("860015536", Me.txtNumIdentificacion.Text, nomArcIncapMedica, Me.fileLicenMadre.FileContent, numRadWeb)
                            End If

                            If Me.fileFotoCedula.HasFile Then
                                nomArcCedula = numRadWeb & "_" & Me.txtNumIdentificacion.Text & abrCedula & DateTime.Now.ToString("yyyyMMdd") & ".pdf"
                                resultadoArchivo = azureFile.SubirArchivoAzureForm("860015536", Me.txtNumIdentificacion.Text, nomArcCedula, Me.fileFotoCedula.FileContent, numRadWeb)
                            End If

                        ElseIf Not Me.fileRegisCivil.HasFile Then
                            Me.errorValidacion.Text = "Alguno de los archivos solicitados no fue cargado, por favor adjuntelo."
                            Me.errorValidacion.Visible = True
                        Else
                            Me.errorValidacion.Text = "Genero error al cargar los archivos, por favor intentelo de nuevo."
                            Me.errorValidacion.Visible = True
                        End If
                    Else
                        Me.errorValidacion.Text = "Genero error al cargar los archivos, por favor intentelo de nuevo."
                        Me.errorValidacion.Visible = True
                    End If

                    If archivosComple Then
                        correo.enviarCorreoHusiOutlook(correoEmpleado, correoJefe, nombre, fecIniIncapRadi, fecFinIncapRadi, "correoPrimeroCompl", numRadWeb, fecRadSis, numIdenti, diasIncapacidad, "", "")
                    Else
                        correo.enviarCorreoHusiOutlook(correoEmpleado, correoJefe, nombre, fecIniIncapRadi, fecFinIncapRadi, "correoPrimeroIncompl", numRadWeb, fecRadSis, numIdenti, diasIncapacidad, "", "")
                    End If

                    Response.Redirect("~/MensajeRadicacion.aspx?numRadWeb=" & numRadWeb & "&fecIniIncapRadi=" & fecIniIncapRadi & "&fecFinIncapRadi=" & fecFinIncapRadi & "&diasIncapRadi=" & diasIncapRadi & "&tipo=correoPrimero", False)
                End If

            End If

        Catch ex As Exception
            Me.btnEnviar.Visible = True
            Me.errorValidacion.Text = "Genero un error inesperado, por favor intentelo de nuevo."
            Me.errorValidacion.Visible = True
        End Try
    End Sub

    Private Function ObtenerArchivoStream() As Stream

        Return Me.fileFotoCedula.FileContent
        Return Nothing
    End Function


#End Region

End Class