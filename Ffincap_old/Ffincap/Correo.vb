Imports System.Data.SqlClient
Imports System.Net
Imports System.Net.Mail
Imports System.Threading.Tasks
Imports Azure.Identity
Imports Microsoft.Graph
Public Class Correo

    Private connectionString As String
    Dim cls As New clsDatos
    Dim sql As String
    Dim ds As DataSet
    Dim dsDos As DataSet
    Dim database As String = ConfigurationManager.ConnectionStrings("database").ConnectionString
    Protected LiteralControl1 As Literal
    Public Sub New()

    End Sub


    Private Async Function GetGraphClient() As Task(Of GraphServiceClient)
        Try
            sql = "SELECT TOP 1 * FROM " & database & "..ConfiguracionCorreo WHERE METODO=@metodo"
            Dim parametros As New List(Of SqlParameter)()
            parametros.Add(New SqlParameter("@metodo", "Husi"))
            Dim ds As DataSet = cls.CrearDSParametros(sql, parametros)
            Dim tenantId As String = ""
            Dim clientId As String = ""
            Dim clientSecret As String = ""
            If ds IsNot Nothing AndAlso ds.Tables.Count > 0 AndAlso ds.Tables(0).Rows.Count > 0 Then
                Dim row As DataRow = ds.Tables(0).Rows(0)
                tenantId = row("tenantId").ToString()
                clientId = row("clientId").ToString()
                clientSecret = row("clientSecret").ToString()
            Else
                Throw New Exception("No se encontró configuración de correo")
            End If
            Dim clientSecretCredential As New ClientSecretCredential(tenantId, clientId, clientSecret)
            Dim graphClient As New GraphServiceClient(clientSecretCredential, {"https://graph.microsoft.com/.default"})
            Return graphClient
        Catch ex As Exception
            RegistrarLog($"Error obteniendo GraphClient: {ex.Message}", "ERROR", "SISTEMA", "GetGraphClient", "")

            Throw
        End Try
    End Function
    Public Async Function enviarCorreoHusiOutlook(correoDestinatario As String, correoJefe As String, nombreIncapacitado As String, fechaIni As String, fechaFin As String, tipoMensaje As String, numRadWeb As String, fecRecepcion As String, numIdenti As String, diasIncapacidad As String, docsFaltan As String, notaObservDocs As String) As Task
        Try
            Dim graphClient As GraphServiceClient = Await GetGraphClient()
            sql = "SELECT  * FROM " & database & "..ConfiguracionCorreo WHERE METODO='Husi'"
            Dim dsConfig As DataSet = cls.CrearDS(sql)
            Dim correoHusi As String = dsConfig.Tables(0).Rows(0)("correo").ToString().Trim()
            Dim asuntoJefe As String = "Incapacidad de " & nombreIncapacitado
            Dim asuntoEmpleado As String = "Incapacidad " & numRadWeb
            Dim fechaHoraActual As DateTime = DateTime.Now
            Dim FechaInicioI As String = ""
            Dim FechaFinI As String = ""
            Dim FechaFF As String = ""
            Dim incapaci As String = ""
            Dim NOMBRESa As String = ""
            If tipoMensaje = "correoPrimeroIncompl" Then
                sql = "SELECT TOP 1 R.NUM_RADICACION_WEB, R.FECHA_INICIA_INCAP, R.FECHA_FF, " &
          "R.FECHA_FINAL_INCAP, R.DIAS_INCAPACIDAD, R.TIPO_CONTINGENCIA, " &
          "R.DOC_INCAP_MEDICA, R.DOC_RESUMEN_ATENCION, R.DOC_FOTO_CEDULA, " &
          "R.DOC_REG_CIV_NACIMIENTO, R.DOC_FURIPS, R.OBSERVACIONES_DOCS, " &
          "E.APELLIDOS_NOMBRES AS NOMBRES " &
          "FROM " & database & "..RADICACIONES_FORMULARIOS R " &
          "LEFT JOIN " & database & "..EMPLEADOS_FORM E ON R.NUMERO_IDENTIFICACION = E.NUMERO_IDENTIFICACION " &
          "WHERE R.NUMERO_IDENTIFICACION = @numIdenti " &
          "AND R.FECHA_INICIA_INCAP = @fechaIni " &
          "AND R.FECHA_FINAL_INCAP = @fechaFin " &
          "ORDER BY R.NUM_RADICACION_WEB DESC"

                Using conn As New SqlConnection(ConfigurationManager.ConnectionStrings("sqlstr").ConnectionString)
                    Using cmd As New SqlCommand(sql, conn)
                        cmd.Parameters.AddWithValue("@numIdenti", numIdenti)
                        cmd.Parameters.AddWithValue("@fechaIni", fechaIni)
                        cmd.Parameters.AddWithValue("@fechaFin", fechaFin)
                        Dim da As New SqlDataAdapter(cmd)
                        ds = New DataSet()
                        da.Fill(ds)
                    End Using
                End Using

                If ds.Tables(0).Rows.Count = 0 Then
                    Return
                End If

                Dim NOMBRES As String = ds.Tables(0).Rows(0)("NOMBRES").ToString().Trim()
                Dim tipoConting As String = ds.Tables(0).Rows(0)("TIPO_CONTINGENCIA").ToString().Trim()
                Dim docIncap As String = ds.Tables(0).Rows(0)("DOC_INCAP_MEDICA").ToString().Trim()
                Dim docResumAten As String = ds.Tables(0).Rows(0)("DOC_RESUMEN_ATENCION").ToString().Trim()
                Dim docFotoCed As String = ds.Tables(0).Rows(0)("DOC_FOTO_CEDULA").ToString().Trim()
                Dim docRegCivNac As String = ds.Tables(0).Rows(0)("DOC_REG_CIV_NACIMIENTO").ToString().Trim()
                Dim docFurips As String = ds.Tables(0).Rows(0)("DOC_FURIPS").ToString().Trim()
                Dim observDocs As String = ds.Tables(0).Rows(0)("OBSERVACIONES_DOCS").ToString().Trim()
                Select Case tipoConting
                    Case "1", "0", "2", "3" : incapaci = "incapacidad"
                    Case "5" : incapaci = "Licencia Maternidad"
                    Case "6" : incapaci = "Licencia Paternidad"
                    Case "4" : incapaci = "incapacidad por accidente de tránsito"
                    Case Else : incapaci = "desconocido"
                End Select
                Dim docsAgrego As Boolean = False
                docsFaltan = ""
                Dim AgregarDoc As Action(Of String) = Sub(nombreDoc As String)
                                                          If Not docsAgrego Then
                                                              docsFaltan = nombreDoc
                                                              docsAgrego = True
                                                          Else
                                                              docsFaltan &= ", " & nombreDoc
                                                          End If
                                                      End Sub

                If tipoConting = "1" OrElse tipoConting = "0" Then
                    If docIncap <> "S" Then AgregarDoc("Incapacidad médica")
                    If docFotoCed <> "S" Then AgregarDoc("Fotocopia cédula")
                ElseIf tipoConting = "5" Then
                    If docIncap <> "S" Then AgregarDoc("Incapacidad médica")
                    If docResumAten <> "S" Then AgregarDoc("Resumen de atención")
                    If docFotoCed <> "S" Then AgregarDoc("Fotocopia cédula")
                    If docRegCivNac <> "S" Then AgregarDoc("Registro civil de nacimiento")
                ElseIf tipoConting = "6" Then
                    If docRegCivNac <> "S" Then AgregarDoc("Registro civil de nacimiento")
                    If docFotoCed <> "S" Then AgregarDoc("Fotocopia cédula")
                    If docResumAten <> "S" Then AgregarDoc("Resumen de atención")
                ElseIf tipoConting = "4" Then
                    If docIncap <> "S" Then AgregarDoc("Incapacidad médica")
                    If docResumAten <> "S" Then AgregarDoc("Resumen de atención")
                    If docFotoCed <> "S" Then AgregarDoc("Fotocopia cédula")
                    If docFurips <> "S" Then AgregarDoc("Furips (Formulario de accidentes de tránsito)")
                ElseIf tipoConting = "2" OrElse tipoConting = "3" Then
                    If docIncap <> "S" Then AgregarDoc("Incapacidad médica")
                    If docFotoCed <> "S" Then AgregarDoc("Fotocopia cédula")
                End If
                notaObservDocs = If(observDocs <> "", "Nota: " & observDocs, "")
            End If
            sql = "SELECT FECHA_INICIA_INCAP,FECHA_FF,FECHA_FINAL_INCAP,E.APELLIDOS_NOMBRES AS NOMBRES " &
      "FROM " & database & "..RADICACIONES_FORMULARIOS R " &
      "LEFT JOIN " & database & "..EMPLEADOS_FORM E ON R.NUMERO_IDENTIFICACION=E.NUMERO_IDENTIFICACION " &
      "WHERE NUM_RADICACION_WEB = @numRadWeb"
            Using conn As New SqlConnection(ConfigurationManager.ConnectionStrings("sqlstr").ConnectionString)
                Using cmd As New SqlCommand(sql, conn)
                    cmd.Parameters.AddWithValue("@numRadWeb", numRadWeb)
                    Dim da As New SqlDataAdapter(cmd)
                    ds = New DataSet()
                    da.Fill(ds)

                    If ds.Tables(0).Rows.Count > 0 Then
                        NOMBRESa = ds.Tables(0).Rows(0)("NOMBRES").ToString().Trim()
                        FechaInicioI = Convert.ToDateTime(ds.Tables(0).Rows(0)("FECHA_INICIA_INCAP")).ToString("yyyy-MM-dd")
                        FechaFinI = Convert.ToDateTime(ds.Tables(0).Rows(0)("FECHA_FINAL_INCAP")).ToString("yyyy-MM-dd")
                        FechaFF = Convert.ToDateTime(ds.Tables(0).Rows(0)("FECHA_FF")).ToString("yyyy-MM-dd")
                    End If
                End Using
            End Using
            ' ── 5. Cuerpos de correo ──────────────────────────────────────────────
            Dim mensajeComplPrimeroEmpl As String = $"
            <html><body style='font-family:Arial,sans-serif;line-height:1.6;color:#333;'>
            <p>Buen día {NOMBRESa}</p>
            <p>Usted ha iniciado el proceso de radicación de una incapacidad o licencia de maternidad o paternidad bajo el número de formulario web <strong>{numRadWeb}</strong> diligenciado el día <strong>{fecRecepcion}</strong>. Su incapacidad o licencia inicia el <strong>{fechaIni}</strong> hasta el <strong>{fechaFin}</strong>, con <strong>{diasIncapacidad}</strong> días de incapacidad.</p>
            <p>Durante los próximos días, recibirá a su correo electrónico institucional, la confirmación de que los documentos por usted aportados corresponden a los requeridos por las Entidades del Sistema General de Seguridad Social en Salud.</p>
            <p>Le agradecemos guardar el documento original de la incapacidad o licencia y sus anexos por si son requeridos por la entidad del Sistema General de Seguridad Social en Salud.</p>
            <p>Recuerde que es responsabilidad de las Entidades del Sistema General de Seguridad Social en Salud el trámite de transcripción, reconocimiento económico y pago de incapacidades y licencias médicas.</p>
            <p>Cordialmente,<br><strong>Área de Compensación y Beneficios</strong><br>Oficina de Gestión Humana</p>
            <p><em>Nota: Por favor, tenga en cuenta que no es necesario responder a este correo porque ha sido generado automáticamente por nuestro sistema. Si requiere algún tipo de asesoría o requiere ayuda, puede comunicarse con la Extensión 1075 o 1084.</em></p>
            </body></html>"
            Dim mensajePrimeroJefe As String = $"
            <html><body style='font-family:Arial,sans-serif;line-height:1.6;color:#333;'>
            <p>Buen día,</p>
            <p>Nos permitimos informar que <strong>{nombreIncapacitado}</strong> ha radicado una incapacidad o licencia médica el día <strong>{fecRecepcion}</strong>. Su incapacidad inicia desde el <strong>{fechaIni}</strong> hasta el <strong>{fechaFin}</strong>, con <strong>{diasIncapacidad}</strong> días de incapacidad.</p>
            <p>Si {nombreIncapacitado} no se encuentra bajo su cargo, por favor reenviar este correo a la siguiente dirección (ndrocha@husi.org.co).</p>
            <p>Cordialmente,<br><strong>Área de Compensación y Beneficios</strong><br>Oficina de Gestión Humana</p>
            <p><em>Nota: Por favor, tenga en cuenta que no es necesario responder a este correo porque ha sido generado automáticamente por nuestro sistema. Si requiere algún tipo de asesoría o requiere ayuda, puede comunicarse con la Extensión 1075 o 1084.</em></p>
            </body></html>"
            Dim mensajeRadCompEmpl As String = $"
            <html>
            <head><style>
                body{{font-family:Arial,sans-serif;line-height:1.6;color:#333;margin:0;padding:0;background-color:#f9f9f9;}}
                .container{{max-width:600px;margin:20px auto;padding:20px;background-color:white;border:1px solid #ddd;border-radius:5px;box-shadow:0 2px 5px rgba(0,0,0,0.1);}}
                .header{{background-color:blue;color:white;padding:10px;border-radius:5px 5px 0 0;text-align:center;}}
                .content{{padding:20px;}}
                .footer{{background-color:#eee;padding:10px;text-align:center;font-size:0.9em;border-radius:0 0 5px 5px;color:#666;}}
            </style></head>
            <body>
                <div class='container'>
                    <div class='header'><h1>Confirmación de Validación de Solicitud</h1></div>
                    <div class='content'>
                        <p>Buen día,{NOMBRESa}</p>
                        <p>Le confirmamos que su solicitud bajo el número de formulario web <strong>{numRadWeb}</strong> diligenciado el día <strong>{fecRecepcion}</strong> con fecha inicio <strong>{FechaInicioI}</strong> y fin <strong>{FechaFinI}</strong> fue validado exitosamente y enviado a la entidad del Sistema General de Seguridad Social en Salud a la cual usted se encuentra afiliado.</p>
                        <p>Cordialmente,<br><strong>Área de Compensación y Beneficios</strong><br>Oficina de Gestión Humana</p>
                        <p><strong>{notaObservDocs}</strong></p>
                        <p><em>Nota: Por favor, tenga en cuenta que no es necesario responder a este correo porque ha sido generado automáticamente por nuestro sistema. Si requiere algún tipo de asesoría o requiere ayuda, puede comunicarse con la Extensión 1075 o 1084.</em></p>
                    </div>
                    <div class='footer'>Hospital Universitario San Ignacio</div>
                </div>
            </body></html>"

            Dim mensajeIncomplPrimeroEmpl As String = $"
            <html>
            <head><style>
                body{{font-family:Arial,sans-serif;line-height:1.6;color:#333;}}
                .container{{width:80%;margin:auto;padding:20px;border:1px solid #ddd;border-radius:10px;background-color:#f9f9f9;}}
                h2{{color:#0056b3;}} .important{{font-weight:bold;color:#d9534f;}} ul{{margin-left:20px;}}
                .footer{{margin-top:20px;font-size:12px;color:#777;}}
            </style></head>
            <body>
            <div class='container'>
                <h2>Notificación de Incapacidad o Licencia</h2>
                <p>Buen día {NOMBRESa}</p>
                <p>Usted inició el proceso de radicación de una incapacidad o licencia de maternidad o paternidad bajo el número de formulario web <strong>{numRadWeb}</strong> diligenciado el día <strong>{fecRecepcion}</strong>.</p>
                <p>Su incapacidad o licencia inicia el <strong>{fechaIni}</strong> hasta el <strong>{fechaFin}</strong>, con <strong>{diasIncapacidad}</strong> días de incapacidad.</p>
                <p class='important'>Para seguir adelante con su solicitud, es necesario aportar toda la documentación necesaria conforme a la normatividad vigente.</p>
                <p>Por lo anterior, solicitamos anexar los siguientes soportes faltantes:</p>
                <ul><li>{docsFaltan}</li></ul>
                <p>Lo invitamos a que, en los próximos dos días, envíe los documentos indicados a través del
                <a href='https://portaldeincapacidades.azurewebsites.net/' target='_blank'>Formulario</a> siguiendo estos pasos:</p>
                <ul>
                    <li>Ingrese al enlace de incapacidades.</li>
                    <li>Haga clic en el botón 'Agregar documentos a una incapacidad ya registrada'.</li>
                    <li>Ingrese su número de identificación y el número de radicación web <strong>{numRadWeb}</strong>.</li>
                    <li>Adjunte el documento faltante en formato PDF según corresponda.</li>
                    <li>Oprima el botón de enviar.</li>
                </ul>
                <p>La documentación suministrada será verificada por el Hospital Universitario San Ignacio. Recuerde que es responsabilidad de las Entidades del Sistema General de Seguridad Social en Salud el trámite de transcripción, reconocimiento económico y pago de incapacidades y licencias médicas.</p>
                <p>Durante los próximos días, recibirá en su correo electrónico institucional la confirmación de que los documentos aportados corresponden a los requeridos.</p>
                <p class='important'>Si no cuenta con los documentos soportes ni cumple con los tiempos de radicación descritos en la Normatividad Vigente, su solicitud no podrá ser tramitada.</p>
                <p>Cordialmente,<br><strong>Área de Compensación y Beneficios<br>Oficina de Gestión Humana</strong></p>
                <p class='footer'><em>Nota: Este correo ha sido generado automáticamente. Si requiere ayuda, puede comunicarse con la Extensión 1075 o 1084.</em></p>
            </div>
            </body></html>"

            Dim mensajeAnalista As String = $"
            <html>
            <head><style>
                body{{font-family:Arial,sans-serif;line-height:1.6;color:#333;margin:0;padding:0;background-color:#f9f9f9;}}
                .container{{max-width:600px;margin:20px auto;padding:20px;background-color:white;border:1px solid #ddd;border-radius:5px;box-shadow:0 2px 5px rgba(0,0,0,0.1);}}
                .header{{background-color:blue;color:white;padding:10px;border-radius:5px 5px 0 0;text-align:center;}}
                .content{{padding:20px;}}
                .footer{{background-color:#eee;padding:10px;text-align:center;font-size:0.9em;border-radius:0 0 5px 5px;color:#666;}}
                a{{color:#009688;text-decoration:none;}} a:hover{{text-decoration:underline;}}
            </style></head>
            <body>
                <div class='container'>
                    <div class='header'><h1>Notificación de Inconsistencia en Documentación</h1></div>
                    <div class='content'>
                        <p>Buen día {NOMBRESa}</p>
                        <p>Le informamos que su solicitud bajo el número de formulario web <strong>{numRadWeb}</strong> diligenciado el día <strong>{FechaFF}</strong> con fecha inicio <strong>{FechaInicioI}</strong> y fin <strong>{FechaFinI}</strong> no fue recepcionado exitosamente.</p>
                        <p>Los siguientes soportes presentan inconsistencias:</p>
                        <p><strong>{docsFaltan}</strong></p>
                        <p><strong>{notaObservDocs}</strong></p>
                        <p>Lo invitamos a que en los próximos dos días, envíe los documentos indicados a través del <a href='https://portaldeincapacidades.azurewebsites.net/'>Portal de Incapacidades</a>, siguiendo los pasos que a continuación se detallan:</p>
                        <ul>
                            <li>Ingrese al enlace de incapacidades.</li>
                            <li>Haga clic en el botón <strong>'Agregar documentos a una incapacidad ya registrada'</strong>.</li>
                            <li>Ingrese su número de identificación y su número de radicación web suministrado el día <strong>{FechaFF}</strong>.</li>
                            <li>Adjunte el documento faltante en formato PDF según corresponda.</li>
                            <li>Oprima el botón de enviar.</li>
                        </ul>
                        <p>La documentación suministrada será verificada por el Hospital Universitario San Ignacio; recuerde que es responsabilidad de las Entidades del Sistema General de Seguridad Social en Salud el trámite de transcripción, reconocimiento económico y pago de incapacidades y licencias médicas.</p>
                        <p>Durante los próximos días, recibirá a su correo electrónico institucional la confirmación de que los documentos aportados corresponden a los requeridos.</p>
                        <p>Le agradecemos guardar el documento original de la incapacidad o licencia y sus anexos por si son requeridos.</p>
                        <p>Es importante recordar que de no contar con los documentos soportes ni cumplir con los tiempos de radicación descritos en la Normatividad Vigente, su solicitud no podrá ser tramitada.</p>
                        <p>Cordialmente,<br><strong>Área de Compensación y Beneficios</strong><br>Oficina de Gestión Humana</p>
                        <p><em>Nota: Por favor, tenga en cuenta que no es necesario responder a este correo porque ha sido generado automáticamente por nuestro sistema. Si requiere ayuda, puede comunicarse con la Extensión 1075 o 1084.</em></p>
                    </div>
                    <div class='footer'>Hospital Universitario San Ignacio</div>
                </div>
            </body></html>"

            Dim mensajeAdjuntosAdici As String = $"
            <html><body style='font-family:Arial,sans-serif;line-height:1.6;color:#333;'>
            <p>Buen día {NOMBRESa}</p>
            <p>La presente es para notificarle que ha registrado los documentos faltantes de una incapacidad o licencia de maternidad o paternidad del número de formulario web <strong>{numRadWeb}</strong> diligenciado el día <strong>{fechaHoraActual.ToString("yyyy-MM-dd")}</strong>. Su incapacidad o licencia inicia el <strong>{fechaIni}</strong> hasta el <strong>{fechaFin}</strong>, con <strong>{diasIncapacidad}</strong> días de incapacidad.</p>
            <p>Durante los próximos días, recibirá a su correo electrónico institucional, la confirmación de que los documentos por usted aportados corresponden a los requeridos por las Entidades del Sistema General de Seguridad Social en Salud.</p>
            <p>Le agradecemos guardar el documento original de la incapacidad o licencia y sus anexos por si son requeridos por la entidad del Sistema General de Seguridad Social en Salud.</p>
            <p>Recuerde que es responsabilidad de las Entidades del Sistema General de Seguridad Social en Salud el trámite de transcripción, reconocimiento económico y pago de incapacidades y licencias médicas.</p>
            <p>Cordialmente,<br><strong>Área de Compensación y Beneficios</strong><br>Oficina de Gestión Humana</p>
            <p><em>Nota: Por favor, tenga en cuenta que no es necesario responder a este correo porque ha sido generado automáticamente por nuestro sistema. Si requiere algún tipo de asesoría o requiere ayuda, puede comunicarse con la Extensión 1075 o 1084.</em></p>
            </body></html>"
            Dim mensajeSegundoContacto As String = $"
<html>
<head><style>
    body{{font-family:Arial,sans-serif;line-height:1.6;color:#333;margin:0;padding:0;background-color:#f9f9f9;}}
    .container{{max-width:600px;margin:20px auto;padding:20px;background-color:white;border:1px solid #ddd;border-radius:5px;box-shadow:0 2px 5px rgba(0,0,0,0.1);}}
    .header{{background-color:#c0392b;color:white;padding:10px;border-radius:5px 5px 0 0;text-align:center;}}
    .content{{padding:20px;}}
    .footer{{background-color:#eee;padding:10px;text-align:center;font-size:0.9em;border-radius:0 0 5px 5px;color:#666;}}
    .important{{font-weight:bold;color:#c0392b;}}
    a{{color:#009688;text-decoration:none;}} a:hover{{text-decoration:underline;}}
</style></head>
<body>
    <div class='container'>
        <div class='header'><h1>Segundo aviso: Documentación pendiente</h1></div>
        <div class='content'>
            <p>Buen día {NOMBRESa}</p>
            <p>Le recordamos que su solicitud bajo el número de formulario web <strong>{numRadWeb}</strong> radicado el día <strong>{FechaFF}</strong> con fecha inicio <strong>{FechaInicioI}</strong> y fin <strong>{FechaFinI}</strong> <span class='important'>aún presenta documentación incompleta</span> y no ha podido ser tramitada.</p>
            <p>Los siguientes soportes continúan pendientes:</p>
            <p><strong>{docsFaltan}</strong></p>
            <p><strong>{notaObservDocs}</strong></p>
            <p class='important'>Este es un segundo y último aviso. De no recibir los documentos en los próximos días hábiles, su solicitud sera remitida a la persona responsable</p>
            <p>Lo invitamos a enviar los documentos indicados a través del <a href='https://portaldeincapacidades.azurewebsites.net/'>Portal de Incapacidades</a>, siguiendo los pasos:</p>
            <ul>
                <li>Ingrese al enlace de incapacidades.</li>
                <li>Haga clic en <strong>'Agregar documentos a una incapacidad ya registrada'</strong>.</li>
                <li>Ingrese su número de identificación y el número de radicación web <strong>{numRadWeb}</strong>.</li>
                <li>Adjunte el documento faltante en formato PDF.</li>
                <li>Oprima el botón de enviar.</li>
            </ul>
            <p>Cordialmente,<br><strong>Área de Compensación y Beneficios</strong><br>Oficina de Gestión Humana</p>
            <p><em>Nota: Este correo ha sido generado automáticamente. Si requiere ayuda, puede comunicarse con la Extensión 1075 o 1084.</em></p>
        </div>
        <div class='footer'>Hospital Universitario San Ignacio</div>
    </div>
</body></html>"

            Dim BuildMessage As Func(Of String, String, String, String, Microsoft.Graph.Models.Message) =
    Function(destinatario As String, asunto As String, cuerpoHtml As String, cc As String) As Microsoft.Graph.Models.Message
        Dim msg As New Microsoft.Graph.Models.Message With {
            .Subject = asunto,
            .Body = New Microsoft.Graph.Models.ItemBody With {
                .ContentType = Microsoft.Graph.Models.BodyType.Html,
                .Content = cuerpoHtml
            },
            .ToRecipients = New List(Of Microsoft.Graph.Models.Recipient) From {
                New Microsoft.Graph.Models.Recipient With {
                    .EmailAddress = New Microsoft.Graph.Models.EmailAddress With {
                        .Address = destinatario
                    }
                }
            }
        }

        If Not String.IsNullOrWhiteSpace(cc) Then
            Dim ccList As New List(Of Microsoft.Graph.Models.Recipient)
            For Each correoCc In cc.Split(";"c)
                If Not String.IsNullOrWhiteSpace(correoCc) Then
                    ccList.Add(New Microsoft.Graph.Models.Recipient With {
                        .EmailAddress = New Microsoft.Graph.Models.EmailAddress With {
                            .Address = correoCc.Trim()
                        }
                    })
                End If
            Next
            msg.CcRecipients = ccList
        End If

        Return msg
    End Function

            ' ── 7. Función auxiliar para enviar con Graph ────────────────────────
            Dim EnviarConGraph As Func(Of String, String, String, String, Task) =
    Async Function(destinatario As String, asunto As String, cuerpoHtml As String, cc As String) As Task
        Dim msg = BuildMessage(destinatario, asunto, cuerpoHtml, cc)
        Dim sendRequest = New Microsoft.Graph.Users.Item.SendMail.SendMailPostRequestBody With {
            .Message = msg,
            .SaveToSentItems = True
        }
        Await graphClient.Users(correoHusi).SendMail.PostAsync(sendRequest)
    End Function

            ' ── 8. Envío según tipoMensaje ───────────────────────────────────────
            Select Case tipoMensaje
                Case "correoPrimeroCompl"
                    Await EnviarConGraph(correoJefe, asuntoJefe, mensajePrimeroJefe, "")
                    Await EnviarConGraph(correoDestinatario, asuntoEmpleado, mensajeComplPrimeroEmpl, "")
                Case "correoPrimeroIncompl"
                    Await EnviarConGraph(correoJefe, asuntoJefe, mensajePrimeroJefe, "")
                    Await EnviarConGraph(correoDestinatario, asuntoEmpleado, mensajeIncomplPrimeroEmpl, "")
                Case "adjuntosAdicionales"
                    Await EnviarConGraph(correoDestinatario, asuntoEmpleado, mensajeAdjuntosAdici, "")
                Case "completoAnalista"
                    Await EnviarConGraph(correoDestinatario, asuntoEmpleado, mensajeRadCompEmpl, "")
                Case "incompletoAnalista"
                    Await EnviarConGraph(correoDestinatario, asuntoEmpleado, mensajeAnalista, "")
                Case "segundoContactoAnalista"
                    Await EnviarConGraph(correoDestinatario, asuntoEmpleado, mensajeSegundoContacto, $"{correoJefe};mquintana@husi.org.co;{correoHusi}")
            End Select
        Catch ex As Exception
            Debug.WriteLine("Error al enviar el correo: " & ex.Message)
            RegistrarLog($"Error enviando correo tipoMensaje={tipoMensaje} numRadWeb={numRadWeb}: {ex.Message}",
    "ERROR", "SISTEMA", "EnviarCorreo", numRadWeb)
        End Try
    End Function
    Private Sub RegistrarLog(mensaje As String, nivel As String, usuario As String, proceso As String, identificador As String)
        Try
            Dim sqlLog As String =
            "INSERT INTO logs (log_message, Nivel, USUARIO, PROCESO, IDENTIFICADOR, Fecha) " &
            "VALUES (@mensaje, @nivel, @usuario, @proceso, @identificador, GETDATE())"
            Dim parametros As New List(Of SqlParameter) From {
            New SqlParameter("@mensaje", mensaje),
            New SqlParameter("@nivel", nivel),
            New SqlParameter("@usuario", usuario),
            New SqlParameter("@proceso", proceso),
            New SqlParameter("@identificador", identificador)
        }
            cls.EjecutarConParametros(sqlLog, parametros)
        Catch
        End Try
    End Sub
End Class
