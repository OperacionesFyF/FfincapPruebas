Imports System.Net
Imports System.Net.Mail
Imports Microsoft.SqlServer
Imports System.Web.Script.Serialization
Imports System.IO
Imports System.Configuration
Imports Microsoft.Office.Interop.Outlook
Imports Azure.Storage
Imports iText.Kernel.Pdf.Colorspace.PdfShading
Imports Microsoft.ReportingServices.Rendering.ExcelRenderer
Imports System.Drawing
Imports System.Runtime.InteropServices

Public Class Correo

    Private connectionString As String
    Dim cls As New clsDatos
    Dim sql As String
    Dim ds As DataSet
    Dim database As String = ConfigurationManager.ConnectionStrings("database").ConnectionString
    Protected LiteralControl1 As Literal

    Public Sub New()

    End Sub

    Public Sub EnviarCorreo(correoDestinatario As String, nombreIncapacitado As String, fechaIni As String, fechaFin As String)
        Dim remitente As String = "developerjulian01@gmail.com"
        Dim contraseña As String = "cdrnhrbwcnyqdhyg"
        Dim asunto As String = "Incapacidad de " & nombreIncapacitado
        Dim fechaHoraActual As DateTime = DateTime.Now
        Dim diasIncapacidad As String = ""
        Dim fechaInicio As DateTime
        Dim fechaFinal As DateTime
        If DateTime.TryParse(fechaIni, fechaInicio) AndAlso DateTime.TryParse(fechaFin, fechaFinal) Then
            Dim diferencia As TimeSpan = fechaFinal - fechaInicio
            Dim diferenciaEnDias As Integer = diferencia.Days + 1
            diasIncapacidad = diferenciaEnDias.ToString()
        Else
            Debug.WriteLine("No se lograron convertir las fechas")
        End If
        Dim cuerpo As String = "
        
        Reciba un cordial saludo Sr(a),

        La presente es para informarle que " & nombreIncapacitado & " ha radicado una incapacidad el día " & fechaHoraActual & ", estará incapacitado(a) desde el " & fechaIni & " hasta el " & fechaFin & ", con " & diasIncapacidad & " días de incapacidad.
 
        Agradezco su atención.
        
        Nota: Por favor, tenga en cuenta que no es necesario responder a este correo porque ha sido generado automáticamente por nuestro sistema.
        "

        ' Configuración
        Dim clienteSmtp As New SmtpClient("smtp.gmail.com")
        clienteSmtp.Port = 587
        clienteSmtp.Credentials = New NetworkCredential(remitente, contraseña)
        clienteSmtp.EnableSsl = True

        Try
            Dim mensaje As New MailMessage(remitente, correoDestinatario, asunto, cuerpo)

            clienteSmtp.Send(mensaje)
            Debug.WriteLine("Correo enviado con éxito.")
        Catch ex As Exception
            Debug.WriteLine("Error al enviar el correo: " & ex.Message)
        End Try
    End Sub

    Public Sub enviarCorreoHusiOutlook(correoDestinatario As String, correoJefe As String, nombreIncapacitado As String, fechaIni As String, fechaFin As String, tipoMensaje As String, numRadWeb As String, fecRecepcion As String, numIdenti As String, diasIncapacidad As String, docsFaltan As String, notaObservDocs As String)
        Try
            Dim correoHusi As String = ConfigurationManager.ConnectionStrings("correoHusiOutlook").ConnectionString
            Dim contraCorreoHusi As String = ConfigurationManager.ConnectionStrings("contraHusiOutlook").ConnectionString
            Dim asuntoJefe As String = "Incapacidad de " & nombreIncapacitado
            Dim asuntoEmpleado As String = "Incapacidad " & numRadWeb
            Dim fechaHoraActual As DateTime = DateTime.Now
            Dim FechaInicioI As String = ""
            Dim FechaFinI As String = ""
            Dim FechaFF As String = ""

            Dim incapaci As String
            If tipoMensaje = "correoPrimeroIncompl" Then
                sql = "SELECT MAX(NUM_RADICACION_WEB) AS NUM_RADICACION_WEB, FECHA_INICIA_INCAP,FECHA_FF, FECHA_FINAL_INCAP, DIAS_INCAPACIDAD, TIPO_CONTINGENCIA, DOC_INCAP_MEDICA, DOC_RESUMEN_ATENCION, DOC_FOTO_CEDULA, DOC_REG_CIV_NACIMIENTO, DOC_FURIPS, OBSERVACIONES_DOCS FROM " & database & "..RADICACIONES_FORMULARIOS" &
                    " WHERE NUMERO_IDENTIFICACION = '" & numIdenti & "'" &
                    " AND FECHA_INICIA_INCAP = '" & fechaIni & "'" &
                    " AND FECHA_FINAL_INCAP = '" & fechaFin & "' GROUP BY NUM_RADICACION_WEB, FECHA_FF,FECHA_INICIA_INCAP, FECHA_FINAL_INCAP, DIAS_INCAPACIDAD, TIPO_CONTINGENCIA, DOC_INCAP_MEDICA, DOC_RESUMEN_ATENCION, DOC_FOTO_CEDULA, DOC_REG_CIV_NACIMIENTO, DOC_FURIPS, OBSERVACIONES_DOCS "
                ds = cls.CrearDS(sql)

                Dim tipoConting As String = ds.Tables(0).Rows(0)("TIPO_CONTINGENCIA").ToString().Trim()
                Dim docIncap As String = ds.Tables(0).Rows(0)("DOC_INCAP_MEDICA").ToString().Trim()
                Dim docResumAten As String = ds.Tables(0).Rows(0)("DOC_RESUMEN_ATENCION").ToString().Trim()
                Dim docFotoCed As String = ds.Tables(0).Rows(0)("DOC_FOTO_CEDULA").ToString().Trim()
                Dim docRegCivNac As String = ds.Tables(0).Rows(0)("DOC_REG_CIV_NACIMIENTO").ToString().Trim()
                Dim docFurips As String = ds.Tables(0).Rows(0)("DOC_FURIPS").ToString().Trim()
                Dim observDocs As String = ds.Tables(0).Rows(0)("OBSERVACIONES_DOCS").ToString().Trim()

                ' Determinar el tipo de incapacidad
                Select Case tipoConting
                    Case "1", "0", "2", "3"
                        incapaci = "incapacidad"
                    Case "5"
                        incapaci = "Licencia Maternidad"
                    Case "6"
                        incapaci = "Licencia Paternidad"
                    Case "4"
                        incapaci = "incapacidad por accidente de tránsito"
                    Case Else
                        incapaci = "desconocido"
                End Select


                Dim docsAgrego As Boolean = False
                docsFaltan = ""
                If tipoConting = "1" Or tipoConting = "0" Then
                    'GENERAL
                    If docIncap <> "S" Then
                        If docsAgrego = False Then
                            docsFaltan = "Incapacidad médica"
                            docsAgrego = True
                        Else
                            docsFaltan = docsFaltan & "Incapacidad médica"
                        End If
                    End If
                    If docFotoCed <> "S" Then
                        If docsAgrego = False Then
                            docsFaltan = "Fotocopia cédula"
                            docsAgrego = True
                        Else
                            docsFaltan = docsFaltan & "Fotocopia cédula"
                        End If
                    End If
                ElseIf tipoConting = "5" Then
                    'MATERNIDAD
                    If docIncap <> "S" Then
                        If docsAgrego = False Then
                            docsFaltan = "Incapacidad médica"
                            docsAgrego = True
                        Else
                            docsFaltan = docsFaltan & "Incapacidad médica"
                        End If
                    End If
                    If docResumAten <> "S" Then
                        If docsAgrego = False Then
                            docsFaltan = "Resumén de atención "
                            docsAgrego = True
                        Else
                            docsFaltan = docsFaltan & "Resumén de atención"
                        End If
                    End If
                    If docFotoCed <> "S" Then
                        If docsAgrego = False Then
                            docsFaltan = "Fotocopia cédula"
                            docsAgrego = True
                        Else
                            docsFaltan = docsFaltan & "Fotocopia cédula"
                        End If
                    End If
                    If docRegCivNac <> "S" Then
                        If docsAgrego = False Then
                            docsFaltan = "Registro civil de nacimiento"
                            docsAgrego = True
                        Else
                            docsFaltan = docsFaltan & "Registro civil de nacimiento"
                        End If
                    End If
                ElseIf tipoConting = "6" Then
                    'PATERNIDAD
                    If docRegCivNac <> "S" Then
                        If docsAgrego = False Then
                            docsFaltan = "Registro civil de nacimiento"
                            docsAgrego = True
                        Else
                            docsFaltan = docsFaltan & "Registro civil de nacimiento"
                        End If
                    End If
                    If docFotoCed <> "S" Then
                        If docsAgrego = False Then
                            docsFaltan = "Fotocopia cédula"
                            docsAgrego = True
                        Else
                            docsFaltan = docsFaltan & "Fotocopia cédula"
                        End If
                    End If
                    If docResumAten <> "S" Then
                        If docsAgrego = False Then
                            docsFaltan = "Resumén de atención "
                            docsAgrego = True
                        Else
                            docsFaltan = docsFaltan & "Resumén de atención"
                        End If
                    End If
                ElseIf tipoConting = "4" Then
                    'TRANSITO
                    If docIncap <> "S" Then
                        If docsAgrego = False Then
                            docsFaltan = "Incapacidad médica"
                            docsAgrego = True
                        Else
                            docsFaltan = docsFaltan & "Incapacidad médica"
                        End If
                    End If
                    If docResumAten <> "S" Then
                        If docsAgrego = False Then
                            docsFaltan = "Resumén de atención"
                            docsAgrego = True
                        Else
                            docsFaltan = docsFaltan & "Resumén de atención "
                        End If
                    End If
                    If docFotoCed <> "S" Then
                        If docsAgrego = False Then
                            docsFaltan = "Fotocopia cédula"
                            docsAgrego = True
                        Else
                            docsFaltan = docsFaltan & "Fotocopia cédula"
                        End If
                    End If
                    If docFurips <> "S" Then
                        If docsAgrego = False Then
                            docsFaltan = "Furips (Formulario de accidentes de tránsito)"
                            docsAgrego = True
                        Else
                            docsFaltan = docsFaltan & "Furips (Formulario de accidentes de tránsito)"
                        End If
                    End If

                ElseIf tipoConting = "2" Or tipoConting = "3" Then
                    'ACCITRABAJO y ENFERPROF
                    If docIncap <> "S" Then
                        If docsAgrego = False Then
                            docsFaltan = "Incapacidad médica"
                            docsAgrego = True
                        Else
                            docsFaltan = docsFaltan & "Incapacidad médica"
                        End If
                    End If
                    If docFotoCed <> "S" Then
                        If docsAgrego = False Then
                            docsFaltan = "Fotocopia cédula"
                            docsAgrego = True
                        Else
                            docsFaltan = docsFaltan & "Fotocopia cédula"
                        End If
                    End If
                End If
                If observDocs <> "" Then
                    notaObservDocs = "Nota: " & observDocs
                Else
                    notaObservDocs = ""
                End If
            End If
            Dim mensajeComplPrimeroEmpl As String = $"
            Buen día,

            Usted ha iniciado el proceso de radicación de una incapacidad o licencia de maternidad o paternidad bajo el número de formulario web {numRadWeb} diligenciado el día {fecRecepcion}. Su incapacidad o licencia inicia el {fechaIni} hasta el {fechaFin}, con {diasIncapacidad} días de incapacidad.
            
            Durante los próximos días, recibirá a su correo electrónico institucional, la confirmación de que los documentos por usted aportados corresponden a los requeridos por las Entidades del Sistema General de Seguridad Social en Salud.

            Le agradecemos guardar el documento original de la incapacidad o licencia y sus anexos por si son requeridos por la entidad del Sistema General de Seguridad Social en Salud.
            
            Recuerde que es responsabilidad de las Entidades del Sistema General de Seguridad Social en Salud el trámite de transcripción, reconocimiento económico y pago de incapacidades y licencias médicas.
            
            Cordialmente,

            Área de Compensación y Beneficios
            Oficina de Gestión Humana

            Nota: Por favor, tenga en cuenta que no es necesario responder a este correo porque ha sido generado automáticamente por nuestro sistema. Si requiere algún tipo de asesoría o requiere ayuda, puede comunicarse con la Extensión 1075 o 1084. 
            "
            Dim mensajePrimeroJefe As String = $"
            Buen día,

            Nos permitimos informar que {nombreIncapacitado} ha radicado una incapacidad o licencia médica el día {fecRecepcion}. Su incapacidad inicia desde el {fechaIni} hasta el {fechaFin}, con {diasIncapacidad} días de incapacidad.
            
            Si {nombreIncapacitado} no se encuentra bajo su cargo, por favor reenviar este correo a la siguiente dirección (ndrocha@husi.org.co).
            
            Cordialmente,

            Área de Compensación y Beneficios
            Oficina de Gestión Humana

            Nota: Por favor, tenga en cuenta que no es necesario responder a este correo porque ha sido generado automáticamente por nuestro sistema. Si requiere algún tipo de asesoría o requiere ayuda, puede comunicarse con la Extensión 1075 o 1084. 
            "
            Dim mensajeRadCompEmpl As String = $"
                        <html>
                        <head>
                            <style>
                            body {{
                                font-family: Arial, sans-serif;
                                line-height: 1.6;
                                color: #333;
                                margin: 0;
                                padding: 0;
                                background-color: #f9f9f9;
                            }}

                            .container {{
                                max-width: 600px;
                                margin: 20px auto;
                                padding: 20px;
                                background-color: white;
                                border: 1px solid #ddd;
                                border-radius: 5px;
                                box-shadow: 0 2px 5px rgba(0, 0, 0, 0.1);
                            }}

                            .header {{
                                background-color: blue;
                                color: white;
                                padding: 10px;
                                border-radius: 5px 5px 0 0;
                                text-align: center;
                            }}

                            .content {{
                                padding: 20px;
                            }}

                            .footer {{
                                background-color: #eee;
                                padding: 10px;
                                text-align: center;
                                font-size: 0.9em;
                                border-radius: 0 0 5px 5px;
                                color: #666;
                            }}

                            p {{
                                margin-bottom: 15px;
                            }}

                            a {{
                                color: #009688;
                                text-decoration: none;
                            }}

                            a:hover {{
                                text-decoration: underline;
                            }}
                        </style>
                        </head>
                        <body>
                            <div class='container'>
                                <div class='header'>
                                    <h1>Confirmación de Validación de Solicitud</h1>
                                </div>
                                <div class='content'>
                                    <p>Buen día,</p>
                                    <p>
                                        Le confirmamos que su solicitud bajo el número de formulario web 
                                        <strong>{numRadWeb}</strong> diligenciado el día <strong>{fecRecepcion}</strong>  con fecha incio{fechaIni} y fin {fechaFin}fue validado 
                                        exitosamente y enviado a la entidad del Sistema General de Seguridad Social en Salud a la 
                                        cual usted se encuentra afiliado.
                                    </p>
                                    <p>Cordialmente,</p>
                                    <p>
                                       <strong>Área de Compensación y Beneficios</strong><br>
                                       Oficina de Gestión Humana
                                    </p>
                                    <p><strong>{notaObservDocs}</strong></p>
                                    <p>
                                        <em>
                                           Nota: Por favor, tenga en cuenta que no es necesario responder a este correo porque ha sido generado automáticamente 
                                           por nuestro sistema. Si requiere algún tipo de asesoría o requiere ayuda, puede comunicarse con la Extensión 1075 o 1084.
                                        </em>
                                    </p>
                                </div>
                                <div class='footer'>
                                    Hospital Universitario San Ignacio
                                </div>
                            </div>
                        </body>
                        </html>"
            Dim mensajeIncomplPrimeroEmpl As String = """
                <!DOCTYPE html>
                <html>
                <head>
                    <style>
                        body 
                {
                            font-family: Arial, sans-serif;
                            line-height:  1.6;
                            color: #333;
                        }
                        .container {
                width:  80%;
                            margin: auto;
                            padding: 20px;
                            border: 1px solid #ddd;
                            border-radius:  10px;
                            background-color:  #f9f9f9;
                        }
                        h2 {
                            color: #0056b3;
                        }
                        p {
                            margin: 10px 0;
                        }
                        .important {
                font-weight: bold;
                            color: #d9534f;
                        }
                        ul {
                            margin-left:  20px;
                        }
                        .footer {
                margin-top:  20px;
                            font-size:  12px;
                            color: #777;
                        }
                    </style>
                </head>
                <body>
                <div class='container'>
                        <h2>Notificación de Incapacidad o Licencia</h2>
                        <p>Buen día,</p>
                        <p>Usted inició el proceso de radicación de una incapacidad o licencia de maternidad o paternidad bajo el número de formulario web <strong>{numRadWeb}</strong> diligenciado el día <strong>{fecRadSis}</strong>.</p>
                        <p>Su incapacidad o licencia inicia el <strong>{fechaIni}</strong> hasta el <strong>{fechaFin}</strong>, con <strong>{diasIncapacidad}</strong> días de incapacidad.</p>
                        <p class='important'>Para seguir adelante con su solicitud, es necesario aportar toda la documentación necesaria conforme a la normatividad vigente.</p>
                        <p>Por lo anterior, solicitamos anexar los siguientes soportes faltantes:</p>
                        <ul>
                <li>{docsFaltan}</li>
                        </ul>
                        <p>Lo invitamos a que, en los próximos dos días, envíe los documentos indicados a través del  
                        <a href='https://portaldeincapacidades.azurewebsites.net/' target='_blank'>Formulario</a> siguiendo estos pasos:</p>

                         <ul>
                            <li>Ingrese al enlace de incapacidades.</li>
                            <li>Haga clic en el botón ‘Agregar documentos a una incapacidad ya registrada’.</li>
                            <li>Ingrese su número de identificación y el número de radicación web <strong>{fecRadSis}</strong>.</li>
                            <li>Adjunte el documento faltante en formato PDF según corresponda.</li>
                            <li>Oprima el botón de enviar.</li>
                        </ul>
                        <p>La documentación suministrada será verificada por el Hospital Universitario San Ignacio. Recuerde que es responsabilidad de las Entidades del Sistema General de Seguridad Social en Salud el trámite de transcripción, reconocimiento económico y pago de incapacidades y licencias médicas.</p>
                        <p>Durante los próximos días, recibirá en su correo electrónico institucional la confirmación de que los documentos aportados corresponden a los requeridos.</p>
                        <p class='important'>Si no cuenta con los documentos soportes ni cumple con los tiempos de radicación descritos en la Normatividad Vigente, su solicitud no podrá ser tramitada.</p>
                        <p>Cordialmente,</p>
                        <p><strong>Área de Compensación y Beneficios<br>Oficina de Gestión Humana</strong></p>
                        <p class='footer'><em>Nota: Este correo ha sido generado automáticamente. Si requiere ayuda, puede comunicarse con la Extensión 1075 o 1084.</em></p>
                    </div>
                </body>
                </html>
                """

            sql = "SELECT FECHA_INICIA_INCAP, FECHA_FF, FECHA_FINAL_INCAP " &
                  "FROM " & database & "..RADICACIONES_FORMULARIOS " &
                  "WHERE NUM_RADICACION_WEB = '" & numRadWeb & "'"

            ds = cls.CrearDS(sql)
            If ds.Tables(0).Rows.Count > 0 Then
                FechaInicioI = Convert.ToDateTime(ds.Tables(0).Rows(0)("FECHA_INICIA_INCAP")).ToString("yyyy-MM-dd")
                FechaFinI = Convert.ToDateTime(ds.Tables(0).Rows(0)("FECHA_FINAL_INCAP")).ToString("yyyy-MM-dd")
                FechaFF = Convert.ToDateTime(ds.Tables(0).Rows(0)("FECHA_FF")).ToString("yyyy-MM-dd")
            End If

            Dim mensajeAnalista As String = $"
<html>
<head>
  <style>
        body {{
            font-family: Arial, sans-serif;
            line-height: 1.6;
            color: #333;
            margin: 0;
            padding: 0;
            background-color: #f9f9f9;
        }}

        .container {{
            max-width: 600px;
            margin: 20px auto;
            padding: 20px;
            background-color: white;
            border: 1px solid #ddd;
            border-radius: 5px;
            box-shadow: 0 2px 5px rgba(0, 0, 0, 0.1);
        }}

        .header {{
            background-color: blue;
            color: white;
            padding: 10px;
            border-radius: 5px 5px 0 0;
            text-align: center;
        }}

        .content {{
            padding: 20px;
        }}

        .footer {{
            background-color: #eee;
            padding: 10px;
            text-align: center;
            font-size: 0.9em;
            border-radius: 0 0 5px 5px;
            color: #666;
        }}

        p {{
            margin-bottom: 15px;
        }}

        a {{
            color: #009688;
            text-decoration: none;
        }}

        a:hover {{
            text-decoration: underline;
        }}
    </style>
</head>
<body>
    <div class='container'><
        <div class='header'>
            <h1>Notificación de Inconsistencia en Documentación</h1>
        </div>
        <div class='content'>
            <p>Buen día,</p>
            <p>
                Le informamos que su solicitud bajo el número de formulario web <strong>{numRadWeb}</strong> diligenciado el día 
                <strong>{FechaFF}</strong> con fecha inicio <strong>{FechaInicioI}</strong> y fin <strong>{FechaFinI}</strong> no fue recepcionado exitosamente.
            </p>
            <p>Los siguientes soportes presentan inconsistencias:</p>
            <p><strong>{docsFaltan}</strong></p>
            <p><strong>{notaObservDocs}</strong></p>

            <p>
                Lo invitamos a que en los próximos dos días, envíe los documentos indicados a través del 
                <a href='https://portaldeincapacidades.azurewebsites.net/'>Portal de Incapacidades</a>.
            </p>
            <p>
               siguiendo los pasos que a continuación se detallan:
             </p>
            <ul>
                <li>Ingrese al enlace de incapacidades.</li>
                <li>Haga clic en el botón <strong>‘Agregar documentos a una incapacidad ya registrada’</strong>.</li>
                <li>Ingrese su número de identificación y su número de radicación web que fue suministrado el día <strong>{FechaFF}</strong>.</li>
                <li>Adjunte el documento faltante en formato PDF según corresponda.</li>
                <li>Oprima el botón de enviar.</li>
            </ul>
            <p>
                La documentación suministrada será verificada por el Hospital Universitario San Ignacio; 
                recuerde que es responsabilidad de las Entidades del Sistema General de Seguridad Social en Salud el trámite de transcripción, 
                reconocimiento económico y pago de incapacidades y licencias médicas.
            </p>
            <p>
                Durante los próximos días, recibirá a su correo electrónico institucional la confirmación de que los documentos aportados 
                corresponden a los requeridos por las Entidades del Sistema General de Seguridad Social en Salud.
            </p>
            <p>
                Le agradecemos guardar el documento original de la incapacidad o licencia y sus anexos por si son requeridos.
            </p>
            <p>
                Es importante recordar que de no contar con los documentos soportes ni cumplir con los tiempos de radicación descritos en la 
                Normatividad Vigente, su solicitud no podrá ser tramitada.
            </p>
            <p>Cordialmente,</p>
            <p>
               <strong>Área de Compensación y Beneficios</strong><br>
               Oficina de Gestión Humana
            </p>
            <p>
                <em>
                   Nota: Por favor, tenga en cuenta que no es necesario responder a este correo porque ha sido generado automáticamente 
                   por nuestro sistema. Si requiere ayuda, puede comunicarse con la Extensión 1075 o 1084.
                </em>
            </p>
        </div>
        <div class='footer'>
            Hospital Universitario San Ignacio
        </div>
    </div>
</body>
</html>"



            Dim mensajeAdjuntosAdici As String = $"Buen día;

            La presente es para notificarle que ha registrado los documentos faltantes de una incapacidad o licencia de maternidad o paternidad del número de formulario web {numRadWeb} diligenciado el día {fechaHoraActual.ToString("yyyy-MM-dd")}. Su incapacidad o licencia inicia el {fechaIni} hasta el {fechaFin}, con {diasIncapacidad} días de incapacidad.
            
            Durante los próximos días, recibirá a su correo electrónico institucional, la confirmación de que los documentos por usted aportados corresponden a los requeridos por las Entidades del Sistema General de Seguridad Social en Salud.
            
            Le agradecemos guardar el documento original de la incapacidad o licencia y sus anexos por si son requeridos por la entidad del Sistema General de Seguridad Social en Salud.
            
            Recuerde que es responsabilidad de las Entidades del Sistema General de Seguridad Social en Salud el trámite de transcripción, reconocimiento económico y pago de incapacidades y licencias médicas.
            
            Cordialmente,

            Área de Compensación y Beneficios
            Oficina de Gestión Humana

            Nota: Por favor, tenga en cuenta que no es necesario responder a este correo porque ha sido generado automáticamente por nuestro sistema. Si requiere algún tipo de asesoría o requiere ayuda, puede comunicarse con la Extensión 1075 o 1084. 

            "

            Dim clienteSmtp As New SmtpClient()
            clienteSmtp.Credentials = New System.Net.NetworkCredential(correoHusi, contraCorreoHusi)
            clienteSmtp.Host = "smtp.office365.com"
            clienteSmtp.Port = 587
            clienteSmtp.EnableSsl = True

            If tipoMensaje = "correoPrimeroCompl" Then
                Dim mensajeJefe As New MailMessage(correoHusi, correoJefe)
                mensajeJefe.Subject = asuntoJefe
                mensajeJefe.Body = mensajePrimeroJefe
                mensajeJefe.IsBodyHtml = True ' Permite HTML
                clienteSmtp.Send(mensajeJefe)

                Dim mensajeEmpleado As New MailMessage(correoHusi, correoDestinatario) With {
                    .Subject = asuntoEmpleado,
                    .Body = mensajeComplPrimeroEmpl,
                    .IsBodyHtml = True
                }
                clienteSmtp.Send(mensajeEmpleado)

            ElseIf tipoMensaje = "correoPrimeroIncompl" Then
                Dim mensajeJefe As New MailMessage(correoHusi, correoJefe) With {
                    .Subject = asuntoJefe,
                    .Body = mensajePrimeroJefe,
                    .IsBodyHtml = True
                }
                clienteSmtp.Send(mensajeJefe)

                Dim mensajeEmpleado As New MailMessage(correoHusi, correoDestinatario) With {
                    .Subject = asuntoEmpleado,
                    .Body = mensajeIncomplPrimeroEmpl,
                    .IsBodyHtml = True
                }
                clienteSmtp.Send(mensajeEmpleado)

            ElseIf tipoMensaje = "adjuntosAdicionales" Then
                Dim mensajeEmpleado As New MailMessage(correoHusi, correoDestinatario) With {
                    .Subject = asuntoEmpleado,
                    .Body = mensajeAdjuntosAdici,
                    .IsBodyHtml = True
                }
                clienteSmtp.Send(mensajeEmpleado)

            ElseIf tipoMensaje = "completoAnalista" Then
                Dim mensajeEmpleado As New MailMessage(correoHusi, correoDestinatario) With {
                        .Subject = asuntoEmpleado,
                        .Body = mensajeRadCompEmpl,
                        .IsBodyHtml = True
                    }


                clienteSmtp.Send(mensajeEmpleado)


            ElseIf tipoMensaje = "incompletoAnalista" Then
                Dim mensajeEmpleado As New MailMessage(correoHusi, correoDestinatario) With {
                    .Subject = asuntoEmpleado,
                    .Body = mensajeAnalista,
                    .IsBodyHtml = True
                }


                clienteSmtp.Send(mensajeEmpleado)
            End If


        Catch ex As Exception
            Debug.WriteLine("Error al enviar el correo: " & ex.Message)
        End Try
    End Sub

End Class
