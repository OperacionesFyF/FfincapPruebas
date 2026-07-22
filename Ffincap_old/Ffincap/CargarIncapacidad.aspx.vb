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
#End Region
#Region "Acciones Forma"
    Protected Sub Page_Load(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.Load
        Try
            inicializarAdvertencia()
            inicializarError()
            inicializarExito()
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
            Dim incapNoCargas As Integer = 0
            Dim cantiRadiConsul As Integer
            Dim cantiRadiTempConsul As Integer
            Dim numRadIncapNoCargas As String = ""
            Dim fechaInicio As DateTime
            Dim fechaFinal As DateTime
            Dim fechaEmpresa As DateTime
            Dim fechaFF As DateTime
            Dim fechaCausacion As DateTime
            Dim formatoFecha As String = "yyyyMMdd"
            Dim existioDato As Boolean = False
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
                        ' ── NUEVA VALIDACIÓN: mismo NUMERO_IDENTIFICACION + NO_RADICACION, sin importar fechas ──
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
                        incapCargaExitosas += 1
                        existioDato = True
                    Catch exLinea As Exception
                        incapNoCargas += 1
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
            ocultarProcesamientoOk()
            reportarExito("Archivo: " & FileUploader.FileName & " fue cargado exitosamente.")
            Me.txtTotalLeidas.Text = totalIncapLeidas
            Me.txtNumCargaExitosa.Text = incapCargaExitosas
            Me.txtNumCargaError.Text = incapNoCargas
            Me.txtNumRadCargaError.Text = numRadIncapNoCargas
            Me.lblTotalLeidas.Visible = True
            Me.lblNumCargaExitosa.Visible = True
            Me.lblNumCargaError.Visible = True
            Me.lblNumRadCargaError.Visible = True
            Me.txtTotalLeidas.Visible = True
            Me.txtNumCargaExitosa.Visible = True
            Me.txtNumCargaError.Visible = True
            Me.txtNumRadCargaError.Visible = True
            Me.btnResultado.Visible = True
        Catch ex As Exception
            reportarError(ex.Message)
            gestionarError.GuardarErrorBD("Error", ex.Message, Session("usuario"))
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
#Region "Control Log"
#End Region
End Class