Imports System.Data
Imports System.IO
Imports System.Data.OleDb
Imports Azure.Storage.Files.Shares
Imports System.Data.SqlClient
Imports System.Globalization
Imports System.Security.Policy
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
            Dim DefaultFileName As String = "Upload/"
            Dim dttable As DataTable = New DataTable()
            Dim estadoIncapacidad As String
            Dim cantiEmpleConsul As Integer
            Dim cantiDiagConsul As Integer
            Dim cantiEmpresaConsul As Integer
            Dim fechaActual As Date
            Dim nit As String = "0"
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
            sql = " DELETE FROM " & database & "..RADICACIONES_RESULTADO_CARGA WHERE USUARIO_CARGA = '" & Session("usuario") & "'"
            ds = cls.CrearDS(sql)
            If Me.FileUploader.HasFile Then
                Try
                    Dim uploadFolderPath As String = Server.MapPath("~/Upload/")
                    If Not Directory.Exists(uploadFolderPath) Then
                        Directory.CreateDirectory(uploadFolderPath)
                    End If
                    Dim csvFileName As String = Path.GetFileName(FileUploader.FileName)
                    Dim csvFilePath As String = Path.Combine(uploadFolderPath, csvFileName)
                    FileUploader.SaveAs(csvFilePath)
                    Using reader As New StreamReader(csvFilePath)
                        Dim leeCsvEncabezado As Boolean = False
                        Do While Not reader.EndOfStream
                            Dim line As String = reader.ReadLine()
                            If String.IsNullOrEmpty(line) Then
                                Exit Do
                            End If
                            If leeCsvEncabezado = False Then
                                leeCsvEncabezado = True
                            Else
                                Dim dataParts As String() = line.Split(";"c)
                                fechaActual = Date.Now
                                totalIncapLeidas = totalIncapLeidas + 1
                                estadoIncapacidad = ""
                                sql = " SELECT COUNT(*) AS CANTIDAD FROM " & database & "..EMPRESAS " &
                                    " WHERE NIT = '" & dataParts(1).ToString().Trim() & "'"
                                ds = cls.CrearDS(sql)
                                cantiEmpresaConsul = Integer.Parse(ds.Tables(0).Rows(0)("CANTIDAD").ToString())
                                sql = " SELECT COUNT(*) AS CANTIDAD FROM " & database & "..DIAGNOSTICOS " &
                                    " WHERE DIAGNOSTICO = '" & dataParts(8).ToString().Trim() & "'"
                                ds = cls.CrearDS(sql)
                                cantiDiagConsul = Integer.Parse(ds.Tables(0).Rows(0)("CANTIDAD").ToString())
                                sql = " SELECT COUNT(*) AS CANTIDAD FROM " & database & "..EMPLEADO " &
                                " WHERE NUMERO_IDENTIFICACION = '" & dataParts(2).ToString().Trim() & "' AND " &
                                " NIT_EMPRESA = '" & dataParts(1).ToString().Trim() & "'"
                                ds = cls.CrearDS(sql)
                                cantiEmpleConsul = Integer.Parse(ds.Tables(0).Rows(0)("CANTIDAD").ToString())
                                If DateTime.TryParseExact(dataParts(5).ToString().Trim(), formatoFecha, CultureInfo.InvariantCulture, DateTimeStyles.None, fechaInicio) Then
                                Else
                                    reportarError("No se logró convertir la fecha inicio: " & fechaInicio)
                                End If
                                If DateTime.TryParseExact(dataParts(6).ToString().Trim(), formatoFecha, CultureInfo.InvariantCulture, DateTimeStyles.None, fechaFinal) Then
                                Else
                                    reportarError("No se logró convertir la fecha fin: " & fechaFinal)
                                End If
                                If DateTime.TryParseExact(dataParts(4).ToString().Trim(), formatoFecha, CultureInfo.InvariantCulture, DateTimeStyles.None, fechaEmpresa) Then
                                Else
                                    reportarError("No se logró convertir la fecha FECRECEMP: " & fechaEmpresa)
                                End If
                                If DateTime.TryParseExact(dataParts(3).ToString().Trim(), formatoFecha, CultureInfo.InvariantCulture, DateTimeStyles.None, fechaFF) Then
                                Else
                                    reportarError("No se logró convertir la fecha FECHA_RECEPCION: " & fechaFF)
                                End If
                                If DateTime.TryParseExact(dataParts(22).ToString().Trim(), formatoFecha, CultureInfo.InvariantCulture, DateTimeStyles.None, fechaCausacion) Then
                                Else
                                    reportarError("No se logró convertir la fecha causacion: " & fechaCausacion)
                                End If
                                sql = "SELECT COUNT(*) AS CANTIDAD FROM " & database & "..RADICACIONES " &
                                          "WHERE NIT = '" & dataParts(1).ToString().Trim() & "' " &
                                          "AND NUMERO_IDENTIFICACION = '" & dataParts(2).ToString().Trim() & "' " &
                                          "AND ( " &
                                          "   (FECHA_INICIO_INCAPACIDAD <> '" & fechaInicio.ToString("yyyy-MM-dd") & "' " &
                                          "   AND DateAdd(day,1,FECHA_INICIO_INCAPACIDAD) = '" & fechaInicio.ToString("yyyy-MM-dd") & "' " &
                                          "   AND DIAS_INCAPACIDAD = '" & dataParts(7).ToString().Trim() & "' " &
                                          "   AND DIAGNOSTICO = '" & dataParts(8).ToString().Trim() & "') " &
                                          "   OR " &
                                          "   (FECHA_INICIO_INCAPACIDAD <> '" & fechaInicio.ToString("yyyy-MM-dd") & "' " &
                                          "   AND DateAdd(day,-1,FECHA_INICIO_INCAPACIDAD) = '" & fechaInicio.ToString("yyyy-MM-dd") & "' " &
                                          "   AND DIAS_INCAPACIDAD = '" & dataParts(7).ToString().Trim() & "' " &
                                          "   AND DIAGNOSTICO = '" & dataParts(8).ToString().Trim() & "') " &
                                          "   OR " &
                                          "   (FECHA_INICIO_INCAPACIDAD = '" & fechaInicio.ToString("yyyy-MM-dd") & "') " &
                                          ")"
                                Debug.WriteLine("CONSULTA DE POSIBLE EXISTE: " & sql)
                                ds = cls.CrearDS(sql)
                                cantiRadiConsul = Integer.Parse(ds.Tables(0).Rows(0)("CANTIDAD").ToString())
                                Dim tipoTramite As String = ""
                                tipoTramite = DeterminarTipoTramite(dataParts)
                                sql = " SELECT NO_RADICACION, NUMERO_IDENTIFICACION, FECHA_INICIO_INCAPACIDAD, FECHA_FIN_INCAPACIDAD FROM " & database & "..RADICACIONES " &
                                        " WHERE NO_RADICACION = '" & dataParts(0).ToString().Trim() & "' AND NUMERO_IDENTIFICACION = '" & dataParts(2).ToString().Trim() & "' AND FECHA_INICIO_INCAPACIDAD = '" &
                                        fechaInicio.ToString("yyyy-MM-dd") & "' AND FECHA_FIN_INCAPACIDAD = '" & fechaFinal.ToString("yyyy-MM-dd") & "' AND " &
                                        " NIT = '" & dataParts(1).ToString().Trim() & "' GROUP BY NO_RADICACION, NUMERO_IDENTIFICACION, FECHA_INICIO_INCAPACIDAD, FECHA_FIN_INCAPACIDAD"
                                ds = cls.CrearDS(sql)
                                If ds.Tables.Count > 0 AndAlso ds.Tables(0).Rows.Count > 0 Then
                                    estadoIncapacidad = "Ya fue ingresada"
                                Else
                                    Dim diferencia As TimeSpan = fechaFinal - fechaInicio
                                    Dim diferenciaEnDias As Integer = diferencia.Days + 1
                                    sql = " SELECT COUNT(*) AS CANTIDAD FROM " & database & "..RADICACIONES " &
                                                " WHERE NO_RADICACION = '" & dataParts(0).ToString().Trim() & "' AND NUMERO_IDENTIFICACION = '" & dataParts(2).ToString().Trim() & "' AND FECHA_INICIO_INCAPACIDAD = '" & fechaInicio.ToString("yyyy-MM-dd") & "' AND FECHA_FIN_INCAPACIDAD = '" & fechaFinal.ToString("yyyy-MM-dd") & "'"
                                    ds = cls.CrearDS(sql)
                                    cantiRadiTempConsul = Integer.Parse(ds.Tables(0).Rows(0)("CANTIDAD").ToString())
                                    If cantiRadiConsul > 0 Then
                                        If estadoIncapacidad = "Ya fue ingresada" Then
                                        Else
                                            estadoIncapacidad = "Posible existe"
                                        End If
                                    ElseIf cantiRadiTempConsul > 0 Then
                                        estadoIncapacidad = "Existe en tabla"
                                    ElseIf cantiDiagConsul < 1 Then
                                        estadoIncapacidad = "Diagnostico no existe"
                                    ElseIf cantiEmpleConsul <= 0 Then
                                        estadoIncapacidad = "Empleado no existe"
                                    ElseIf tipoTramite <> "" And tipoTramite <> "ok" Then
                                        estadoIncapacidad = tipoTramite
                                    ElseIf diferenciaEnDias <> dataParts(7).ToString().Trim() Then
                                        estadoIncapacidad = "Dias incorrectos"
                                    Else
                                        estadoIncapacidad = "Ok"
                                    End If
                                End If
                                Try
                                    If cantiEmpresaConsul <= 0 Then
                                        incapNoCargas = incapNoCargas + 1
                                        If numRadIncapNoCargas = "" Then
                                            numRadIncapNoCargas = dataParts(0).ToString().Trim() & " - Nit no existe "
                                        Else
                                            numRadIncapNoCargas = numRadIncapNoCargas & " | " & dataParts(0).ToString().Trim() & " - Nit no existe "
                                        End If
                                    Else
                                        sql = "INSERT INTO RADICACIONES_RESULTADO_CARGA (NO_RADICACION, NIT, NUMERO_IDENTIFICACION, FECRECEMP, FECHA_RECEPCION, FECHA_INICIO_INCAPACIDAD, FECHA_FIN_INCAPACIDAD, DIAS_INCAPACIDAD, DIAGNOSTICO, ORIGEN_ENFERMEDAD, TIPO_CONTINGENCIA, TIPO_ATENCION, TRAMITE, DOCUMENTO_ANEXO, TOTAL_DOCUMENTOS_ENTREGADOS, PRORGA, OBSERV, TXTMEDNUMIDE, TXTMEDNOM, TXTMEDRM, TXTMEDTELCTO, TXTNUMINCEPS, FLGREL, FECCAU, VALINC, ESTADO_CARGA, FECUSUARIOCARGA, USUARIO_CARGA)" &
                                            " VALUES ('" & dataParts(0).ToString().Trim() & "','" & dataParts(1).ToString().Trim() & "','" &
                                            dataParts(2).ToString().Trim() & "','" & fechaEmpresa.ToString("yyyy-MM-dd") & "','" &
                                            fechaFF.ToString("yyyy-MM-dd") & "','" & fechaInicio.ToString("yyyy-MM-dd") & "','" &
                                            fechaFinal.ToString("yyyy-MM-dd") & "','" & dataParts(7).ToString().Trim() & "','" &
                                            dataParts(8).ToString().Trim() & "'," & dataParts(9).ToString().Trim() & "," &
                                            dataParts(10).ToString().Trim() & "," & dataParts(11).ToString().Trim() & "," &
                                            dataParts(12).ToString().Trim() & ",'" & dataParts(13).ToString().Trim() & "'," &
                                            dataParts(14).ToString().Trim() & ",'N','" & dataParts(15).ToString().Trim() & "','" &
                                            dataParts(16).ToString().Trim() & "','" & dataParts(17).ToString().Trim() & "','" &
                                            dataParts(18).ToString().Trim() & "','" & dataParts(19).ToString().Trim() & "','" &
                                            dataParts(20).ToString().Trim() & "','" & dataParts(21).ToString().Trim() & "','" & fechaCausacion.ToString("yyyy-MM-dd") & "'," &
                                            dataParts(23).ToString().Trim() & ",'" & estadoIncapacidad & "','" &
                                            fechaActual.ToString("yyyy-MM-dd") & "','" & Session("usuario") & "')"
                                        cls.Ejecutar(sql)
                                        Dim logSql As String = "INSERT INTO logs (log_message, Fecha, Nivel, USUARIO, PROCESO, IDENTIFICADOR) VALUES (" &
                                            "'Se cargo  una incapacidad con no radicacion " & dataParts(0).ToString().Trim() &
                                            " para el empleado con numero de identificacion " & dataParts(2).ToString().Trim() &
                                            " para la empresa con Nit " & dataParts(1).ToString().Trim() &
                                            " el dia " & fechaActual.ToString("yyyy-MM-dd HH:mm:ss") &
                                            " con la fecha inicio " & fechaInicio.ToString("yyyy-MM-dd") &
                                            " y fin de la incapacidad " & fechaFinal.ToString("yyyy-MM-dd") & "', " &
                                            "'INFO', '" & Session("usuario") & "', 'CargaRadicacion', '" & dataParts(0).ToString().Trim() & "')"
                                        cls.Ejecutar(logSql)
                                        Debug.WriteLine("Insert en logs: " & logSql)
                                        incapCargaExitosas = incapCargaExitosas + 1
                                    End If
                                    existioDato = True
                                Catch ex As Exception
                                    incapNoCargas = incapNoCargas + 1
                                    If numRadIncapNoCargas = "" Then
                                        numRadIncapNoCargas = dataParts(0).ToString().Trim() & " - error inserción "
                                    Else
                                        numRadIncapNoCargas = numRadIncapNoCargas & " | " & dataParts(0).ToString().Trim() & " - error inserción "
                                    End If
                                End Try
                            End If
                        Loop
                        If existioDato = False Then
                            reportarAdvertencia("Deben existir datos en el archivo a cargar.")
                        Else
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
                        End If
                    End Using
                    File.Delete(csvFilePath)
                Catch ex As Exception
                    reportarError(ex.Message)
                End Try
            Else
                reportarError("El archivo especificado no existe. Favor validar.")
            End If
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
                        If atencion = "1" Or atencion = "2" Then
                            Return If(tramite = "1", "ok", "tramiteIncon")
                        Else
                            Return "atencionIncon"
                        End If
                    Case "5"
                        If atencion = "1" Or atencion = "2" Then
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
                        If atencion = "1" Or atencion = "2" Then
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