Imports System.Data.SqlClient
Imports System.Globalization
Imports System.IO

Public Class CargarIncapacidad
    Inherits System.Web.UI.Page

#Region "Propiedades Forma"
    Dim cls As New clsDatos
    Dim sql As String
    Dim sqlLog As String
    Dim ds As DataSet
    Dim azureFile As New AzureFile
    Dim gestionarError As New GestionarError
    Dim database As String = ConfigurationManager.ConnectionStrings("database").ConnectionString

    ' ============================================================
    ' MÉTODO DE AUDITORÍA PARA REGISTRAR ACCIONES
    ' ============================================================
    Private Sub RegistrarAccionUsuario(accion As String, Optional cantidad As Integer = 1)
        Try
            Dim usuario As String = If(Session("usuario") IsNot Nothing, Session("usuario").ToString(), "ANONIMO")
            Dim fechaHoy As Date = Date.Today

            Dim columna As String = ""

            Select Case accion
                ' === CARGAS ===
                Case "CARGA_INCAP" : columna = "CANT_CARGA_INCAP"

                ' === CAMBIOS DE ESTADO ===
                Case "ESTADO_1" : columna = "CANT_ESTADO_1"
                Case "ESTADO_2" : columna = "CANT_ESTADO_2"
                Case "ESTADO_3" : columna = "CANT_ESTADO_3"
                Case "ESTADO_4" : columna = "CANT_ESTADO_4"
                Case "ESTADO_5" : columna = "CANT_ESTADO_5"
                Case "ESTADO_6" : columna = "CANT_ESTADO_6"
                Case "ESTADO_7" : columna = "CANT_ESTADO_7"
                Case "ESTADO_9" : columna = "CANT_ESTADO_9"
                Case "ESTADO_10" : columna = "CANT_ESTADO_10"
                Case "ESTADO_11" : columna = "CANT_ESTADO_11"
                Case "ESTADO_12" : columna = "CANT_ESTADO_12"
                Case "ESTADO_14" : columna = "CANT_ESTADO_14"

                ' === OTRAS ===
                Case "REGISTRO_NUEVO" : columna = "CANT_REGISTROS_NUEVOS"
                Case "ACTUALIZACION" : columna = "CANT_ACTUALIZACIONES"
                Case "PDF_SUBIDO" : columna = "CANT_PDF_SUBIDOS"
                Case "PDF_DESCARGADO" : columna = "CANT_PDF_DESCARGADOS"

                Case Else : Return
            End Select

            Dim sqlAud As String = $" 
                IF EXISTS (SELECT 1 FROM AUDITORIA_ACCIONES_USUARIO 
                           WHERE USUARIO = @usuario AND FECHA = @fecha)
                BEGIN
                    UPDATE AUDITORIA_ACCIONES_USUARIO 
                    SET 
                        {columna} = {columna} + @cantidad,
                        TOTAL_ACCIONES = TOTAL_ACCIONES + @cantidad,
                        ULTIMA_ACTUALIZACION = SWITCHOFFSET(GETDATE(), '-05:00')
                    WHERE USUARIO = @usuario AND FECHA = @fecha
                END
                ELSE
                BEGIN
                    INSERT INTO AUDITORIA_ACCIONES_USUARIO (
                        USUARIO, FECHA, {columna}, TOTAL_ACCIONES, ULTIMA_ACTUALIZACION
                    )
                    VALUES (@usuario, @fecha, @cantidad, @cantidad, SWITCHOFFSET(GETDATE(), '-05:00'))
                END
            "

            Dim parametros As New List(Of SqlParameter)()
            parametros.Add(New SqlParameter("@usuario", usuario))
            parametros.Add(New SqlParameter("@fecha", fechaHoy))
            parametros.Add(New SqlParameter("@cantidad", cantidad))
            cls.EjecutarConParametros(sqlAud, parametros)

        Catch ex As Exception
            ' Log silencioso
        End Try
    End Sub
#End Region

#Region "Acciones Forma"
    Protected Sub Page_Load(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.Load
        Try
            If Not IsPostBack Then
                inicializarAdvertencia()
                inicializarError()
                inicializarExito()
                Me.gvNoCargados.Visible = False
            End If
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub
#End Region

#Region "Acciones objetos"
    Protected Sub btnCargar_Click(ByVal sender As Object, ByVal e As EventArgs) Handles btnCargar.Click
        Try
            CargarArchivo()
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub

    Protected Sub btnResultado_Click(ByVal sender As Object, ByVal e As EventArgs) Handles btnResultado.Click
        Try
            Response.Redirect("~/ListadoCargaIncapacidad.aspx", False)
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub
#End Region

#Region "Funciones usuario"
    Private Sub CargarArchivo()
        Try
            Dim estadoIncapacidad As String
            Dim cantiEmpleConsul As Integer
            Dim cantiDiagConsul As Integer
            Dim cantiEmpresaConsul As Integer
            Dim fechaActual As Date
            Dim totalIncapLeidas As Integer = 0
            Dim incapCargaExitosas As Integer = 0
            Dim incapNoOk As Integer = 0
            Dim incapNoCargas As Integer = 0
            Dim cantiRadiConsul As Integer
            Dim cantiRadiTempConsul As Integer
            Dim fechaInicio As DateTime
            Dim fechaFinal As DateTime
            Dim fechaEmpresa As DateTime
            Dim fechaFF As DateTime
            Dim fechaCausacion As DateTime
            Dim formatoFecha As String = "yyyyMMdd"
            Dim existioDato As Boolean = False

            ' ── DataTable para los rechazados ──
            Dim dtNoCargados As New DataTable()
            dtNoCargados.Columns.Add("NO_RADICACION", GetType(String))
            dtNoCargados.Columns.Add("ESTADO_CARGA", GetType(String))

            sql = "DELETE FROM " & database & "..RADICACIONES_RESULTADO_CARGA WHERE USUARIO_CARGA = '" & Session("usuario") & "'"
            cls.Ejecutar(sql)

            If Not FileUploader.HasFile Then
                reportarError("El archivo especificado no existe. Favor validar.")
                Exit Sub
            End If

            Dim uploadFolderPath As String = Server.MapPath("~/Upload/")
            If Not Directory.Exists(uploadFolderPath) Then
                Directory.CreateDirectory(uploadFolderPath)
            End If

            Dim csvFileName As String = Path.GetFileName(FileUploader.FileName)
            Dim csvFilePath As String = Path.Combine(uploadFolderPath, csvFileName)
            FileUploader.SaveAs(csvFilePath)

            Using parser As New Microsoft.VisualBasic.FileIO.TextFieldParser(csvFilePath)
                parser.TextFieldType = FileIO.FieldType.Delimited
                parser.SetDelimiters(";", ",")
                parser.HasFieldsEnclosedInQuotes = True
                Dim leeCsvEncabezado As Boolean = False

                While Not parser.EndOfData
                    Dim dataParts As String() = parser.ReadFields()
                    If Not leeCsvEncabezado Then
                        leeCsvEncabezado = True
                        Continue While
                    End If

                    If dataParts Is Nothing OrElse dataParts.Length < 24 Then
                        cls.Ejecutar(
                            "INSERT INTO logs (log_message, Fecha, Nivel, USUARIO, PROCESO, IDENTIFICADOR) VALUES (" &
                            "'Línea CSV con columnas incompletas. Columnas: " & If(dataParts Is Nothing, 0, dataParts.Length) & "'," &
                            "'" & Date.Now.ToString("yyyy-MM-dd HH:mm:ss") & "','ERROR','" & Session("usuario") &
                            "','CargaRadicacion','CSV')"
                        )
                        Continue While
                    End If

                    Try
                        fechaActual = Date.Now
                        totalIncapLeidas += 1
                        estadoIncapacidad = ""

                        sql = "SELECT COUNT(*) CANTIDAD FROM " & database & "..EMPRESAS WHERE NIT = '" & dataParts(1).Trim() & "'"
                        cantiEmpresaConsul = Integer.Parse(cls.CrearDS(sql).Tables(0).Rows(0)("CANTIDAD").ToString())

                        sql = "SELECT COUNT(*) CANTIDAD FROM " & database & "..DIAGNOSTICOS WHERE DIAGNOSTICO = '" & dataParts(8).Trim() & "'"
                        cantiDiagConsul = Integer.Parse(cls.CrearDS(sql).Tables(0).Rows(0)("CANTIDAD").ToString())

                        sql = "SELECT COUNT(*) CANTIDAD FROM " & database & "..EMPLEADO WHERE NUMERO_IDENTIFICACION = '" &
                              dataParts(2).Trim() & "' AND NIT_EMPRESA = '" & dataParts(1).Trim() & "'"
                        cantiEmpleConsul = Integer.Parse(cls.CrearDS(sql).Tables(0).Rows(0)("CANTIDAD").ToString())

                        If Not DateTime.TryParseExact(dataParts(5).Trim(), formatoFecha, CultureInfo.InvariantCulture, DateTimeStyles.None, fechaInicio) _
                        OrElse Not DateTime.TryParseExact(dataParts(6).Trim(), formatoFecha, CultureInfo.InvariantCulture, DateTimeStyles.None, fechaFinal) _
                        OrElse Not DateTime.TryParseExact(dataParts(4).Trim(), formatoFecha, CultureInfo.InvariantCulture, DateTimeStyles.None, fechaEmpresa) _
                        OrElse Not DateTime.TryParseExact(dataParts(3).Trim(), formatoFecha, CultureInfo.InvariantCulture, DateTimeStyles.None, fechaFF) _
                        OrElse Not DateTime.TryParseExact(dataParts(22).Trim(), formatoFecha, CultureInfo.InvariantCulture, DateTimeStyles.None, fechaCausacion) Then
                            Throw New Exception("Error convirtiendo fechas")
                        End If

                        sql = "SELECT COUNT(*) CANTIDAD FROM " & database & "..RADICACIONES WHERE NIT='" & dataParts(1).Trim() &
                              "' AND NUMERO_IDENTIFICACION='" & dataParts(2).Trim() & "' AND FECHA_INICIO_INCAPACIDAD='" &
                              fechaInicio.ToString("yyyy-MM-dd") & "'"
                        cantiRadiConsul = Integer.Parse(cls.CrearDS(sql).Tables(0).Rows(0)("CANTIDAD").ToString())

                        ' ── VALIDACIÓN: mismo NUMERO_IDENTIFICACION + NO_RADICACION, sin importar fechas ──
                        Dim sqlRadicadoMismaPersona As String =
                            "SELECT COUNT(*) CANTIDAD FROM " & database & "..RADICACIONES WHERE NO_RADICACION = '" &
                            dataParts(0).Trim() & "' AND NUMERO_IDENTIFICACION = '" & dataParts(2).Trim() & "'"
                        Dim cantiRadicadoMismaPersona As Integer =
                            Integer.Parse(cls.CrearDS(sqlRadicadoMismaPersona).Tables(0).Rows(0)("CANTIDAD").ToString())

                        Dim diferenciaEnDias As Integer = (fechaFinal - fechaInicio).Days + 1
                        Dim tipoTramite As String = DeterminarTipoTramite(dataParts)

                        If cantiRadiConsul > 0 Then
                            estadoIncapacidad = "Existe en tabla"
                        ElseIf cantiRadicadoMismaPersona > 0 Then
                            estadoIncapacidad = "Radicado ya existe para esta persona con fechas diferentes"
                        ElseIf cantiDiagConsul < 1 Then
                            estadoIncapacidad = "Diagnostico no existe"
                        ElseIf cantiEmpleConsul <= 0 Then
                            estadoIncapacidad = "Empleado no existe"
                        ElseIf tipoTramite <> "ok" Then
                            estadoIncapacidad = tipoTramite
                        ElseIf diferenciaEnDias <> Integer.Parse(dataParts(7)) Then
                            estadoIncapacidad = "Dias incorrectos"
                        Else
                            estadoIncapacidad = "Ok"
                        End If

                        sql =
                            "INSERT INTO RADICACIONES_RESULTADO_CARGA " &
                            "(NO_RADICACION,NIT,NUMERO_IDENTIFICACION,FECRECEMP,FECHA_RECEPCION,FECHA_INICIO_INCAPACIDAD," &
                            "FECHA_FIN_INCAPACIDAD,DIAS_INCAPACIDAD,DIAGNOSTICO,ORIGEN_ENFERMEDAD,TIPO_CONTINGENCIA," &
                            "TIPO_ATENCION,TRAMITE,DOCUMENTO_ANEXO,TOTAL_DOCUMENTOS_ENTREGADOS,PRORGA,OBSERV," &
                            "TXTMEDNUMIDE,TXTMEDNOM,TXTMEDRM,TXTMEDTELCTO,TXTNUMINCEPS,FLGREL,FECCAU,VALINC,ESTADO_CARGA," &
                            "FECUSUARIOCARGA,USUARIO_CARGA) VALUES (" &
                            "'" & dataParts(0).Trim() & "','" & dataParts(1).Trim() & "','" & dataParts(2).Trim() & "','" &
                            fechaEmpresa.ToString("yyyy-MM-dd") & "','" & fechaFF.ToString("yyyy-MM-dd") & "','" &
                            fechaInicio.ToString("yyyy-MM-dd") & "','" & fechaFinal.ToString("yyyy-MM-dd") & "'," &
                            dataParts(7).Trim() & ",'" & dataParts(8).Trim() & "'," & dataParts(9).Trim() & "," &
                            dataParts(10).Trim() & "," & dataParts(11).Trim() & "," & dataParts(12).Trim() & ",'" &
                            dataParts(13).Trim() & "'," & dataParts(14).Trim() & ",'N','" & dataParts(15).Trim() & "','" &
                            dataParts(16).Trim() & "','" & dataParts(17).Trim() & "','" & dataParts(18).Trim() & "','" &
                            dataParts(19).Trim() & "','" & dataParts(20).Trim() & "','" & dataParts(21).Trim() & "','" &
                            fechaCausacion.ToString("yyyy-MM-dd") & "'," & dataParts(23).Trim() & ",'" &
                            estadoIncapacidad & "','" & fechaActual.ToString("yyyy-MM-dd") & "','" &
                            Session("usuario") & "')"
                        cls.Ejecutar(sql)

                        ' ── Separar contadores ──
                        ' "Ok"              -> cargados exitosamente
                        ' Cualquier otro    -> No OK
                        ' El detalle de "No cargados" SOLO se llena en el Catch (excepciones técnicas)
                        If estadoIncapacidad = "Ok" Then
                            incapCargaExitosas += 1
                        Else
                            incapNoOk += 1
                        End If
                        existioDato = True

                    Catch exLinea As Exception
                        ' Error técnico: cuenta como No OK y como No cargado
                        incapNoOk += 1
                        incapNoCargas += 1
                        dtNoCargados.Rows.Add(dataParts(0).Trim(), "Excepción: " & exLinea.Message.Replace("'", ""))

                        cls.Ejecutar(
                            "INSERT INTO logs (log_message,Fecha,Nivel,USUARIO,PROCESO,IDENTIFICADOR) VALUES (" &
                            "'Error NO_RADICACION " & dataParts(0).Trim() & ": " & exLinea.Message.Replace("'", "") & "'," &
                            "'" & Date.Now.ToString("yyyy-MM-dd HH:mm:ss") & "','ERROR','" & Session("usuario") &
                            "','CargaRadicacion','" & dataParts(0).Trim() & "')"
                        )
                    End Try
                End While
            End Using

            File.Delete(csvFilePath)

            If Not existioDato Then
                cls.Ejecutar(
                    "INSERT INTO logs (log_message,Fecha,Nivel,USUARIO,PROCESO,IDENTIFICADOR) VALUES (" &
                    "'Archivo CSV sin registros válidos'," &
                    "'" & Date.Now.ToString("yyyy-MM-dd HH:mm:ss") & "','WARN','" & Session("usuario") &
                    "','CargaRadicacion','CSV')"
                )
                reportarAdvertencia("Deben existir datos en el archivo a cargar.")
            Else
                reportarExito("Archivo cargado correctamente.")
            End If

            If totalIncapLeidas > 0 Then
                RegistrarAccionUsuario("CARGA_INCAP", totalIncapLeidas)
            End If

            ' ── Asignar resultados a los controles ANTES de ocultar ──
            Me.txtTotalLeidas.Text = totalIncapLeidas
            Me.txtNumCargaExitosa.Text = incapCargaExitosas
            Me.txtNumNoOk.Text = incapNoOk
            Me.txtNumCargaError.Text = incapNoCargas

            ' ── GridView de rechazados (solo excepciones técnicas) ──
            If dtNoCargados.Rows.Count > 0 Then
                Me.gvNoCargados.DataSource = dtNoCargados
                Me.gvNoCargados.DataBind()
                Me.gvNoCargados.Visible = True
            Else
                Me.gvNoCargados.Visible = False
            End If

            Me.lblTotalLeidas.Visible = True
            Me.lblNumCargaExitosa.Visible = True
            Me.lblNumNoOk.Visible = True
            Me.lblNumCargaError.Visible = True
            Me.lblNumRadCargaError.Visible = True
            Me.txtTotalLeidas.Visible = True
            Me.txtNumCargaExitosa.Visible = True
            Me.txtNumNoOk.Visible = True
            Me.txtNumCargaError.Visible = True
            Me.btnResultado.Visible = True

            ocultarProcesamientoOk()

            reportarExito("Archivo: " & FileUploader.FileName & " fue cargado exitosamente.")

        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub

    Private Function DeterminarTipoTramite(dataParts As String()) As String
        Dim origen As String = dataParts(9).Trim()
        Dim contingencia As String = dataParts(10).Trim()
        Dim atencion As String = dataParts(11).Trim()
        Dim tramite As String = dataParts(12).Trim()

        Select Case origen
            Case "1"
                Select Case contingencia
                    Case "1", "4"
                        If atencion = "1" OrElse atencion = "2" Then
                            Return If(tramite = "1", "ok", "tramiteIncon")
                        Else
                            Return "atencionIncon"
                        End If

                    Case "5"
                        If atencion = "1" OrElse atencion = "2" Then
                            Return If(tramite = "2", "ok", "tramiteIncon")
                        Else
                            Return "atencionIncon"
                        End If

                    Case "6"
                        If atencion = "1" Then
                            Return If(tramite = "3", "ok", "tramiteIncon")
                        Else
                            Return "atencionIncon"
                        End If

                    Case Else
                        Return "contingenciaIncon"
                End Select

            Case "2"
                Select Case contingencia
                    Case "3", "2"
                        If atencion = "1" OrElse atencion = "2" Then
                            Return If(tramite = "1", "ok", "tramiteIncon")
                        Else
                            Return "atencionIncon"
                        End If

                    Case Else
                        Return "contingenciaIncon"
                End Select

            Case Else
                Return "origenIncon"
        End Select
    End Function
#End Region

#Region "Procesamiento OK"
    Private Sub ocultarProcesamientoOk()
        Try
            ' ⚠️ NO ocultamos gvNoCargados porque debe verse el detalle de rechazados.
            ' Excluimos su ID explícitamente.
            Dim prefijos As String() = {"lbl", "txt", "img", "tbl", "btn", "ddl", "mvi", "check"}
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
                ' Excluir explícitamente el GridView de rechazados
                If ctrl.ID.Equals("gvNoCargados", StringComparison.OrdinalIgnoreCase) Then
                    ctrl.Visible = True
                Else
                    For Each prefijo As String In prefijos
                        If ctrl.ID.StartsWith(prefijo, StringComparison.OrdinalIgnoreCase) Then
                            ctrl.Visible = False
                            Exit For
                        End If
                    Next
                End If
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

#Region "Control Log"
#End Region

End Class