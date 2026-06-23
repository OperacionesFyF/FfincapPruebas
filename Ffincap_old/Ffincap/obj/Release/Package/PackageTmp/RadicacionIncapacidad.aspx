<%@ Page Language="vb" AutoEventWireup="false" CodeBehind="RadicacionIncapacidad.aspx.vb" Inherits="Ffincap.RadicacionIncapacidad" %>

<!DOCTYPE html>
<html xmlns="http://www.w3.org/1999/xhtml">
<head runat="server">
    <meta charset="UTF-8" />
    <meta name="viewport" content="width=device-width, initial-scale=1" />
    <title>Radicación de la incapacidad</title>
    <style>
        html, body {
            margin: 0;
            padding: 0;
            background-color: #FFFFFF;
        }
        body {
            font-family: Arial, sans-serif;
        }
        .errorText {
            color: red;
            font-weight: bold;
            font-size: 11.5px;
        }
    </style>
    <link rel="stylesheet" type="text/css" href="App_Themes/Tema1/formExterno.css"/>

    <script type="text/javascript">

        /*window.onload = function () {
        };*/

        function valNumIdentificacion() {
            var txtNumIdentificacion = document.getElementById("<%= txtNumIdentificacion.ClientID %>");
            var numericRegex = /^[0-9]+$/;

            var validNumIden = true;

            if (txtNumIdentificacion.value.trim() === "") {
                console.log('esta vacio');
                validNumIden = false;
                errorNumIdent.style.display = 'block';
                errorNumIdentTipo.style.display = 'none';
            } else if (!numericRegex.test(txtNumIdentificacion.value.trim())) {
                console.log('no es númerico');
                validNumIden = false;
                errorNumIdent.style.display = 'none';
                errorNumIdentTipo.style.display = 'block';
            } 

            return validNumIden;
        }

        function calcularDias(){
            var txtFecInicia = document.getElementById("<%= txtFecInicia.ClientID %>");
            var txtFecFinal = document.getElementById("<%= txtFecFinal.ClientID %>");
            var txtDias = document.getElementById("<%= txtDias.ClientID %>");
            var fechaIniciaStr = txtFecInicia.value.trim();
            var fechaFinalStr = txtFecFinal.value.trim();
            errorFecIniMayor.style.display = 'none';

            if (fechaIniciaStr !== "" && fechaFinalStr !== "") {
                var fechaInicia = new Date(fechaIniciaStr);
                var fechaFinal = new Date(fechaFinalStr);

                if (fechaFinal < fechaInicia) {
                    errorFecIniMayor.style.display = 'block';
                    txtDias.value = "";
                    return; 
                }

                var diferenciaMilisegundos = fechaFinal - fechaInicia;
                var diasDeDiferencia = (Math.ceil(diferenciaMilisegundos / (1000 * 60 * 60 * 24))) + 1;
                txtDias.value = diasDeDiferencia;
            }
        };

        function validarForm() {
            var txtNumIdentificacion = document.getElementById("<%= txtNumIdentificacion.ClientID %>");
            var checkTipoEntidadEps = document.getElementById("<%= checkTipoEntidadEps.ClientID %>");
            var checkTipoEntidadPre = document.getElementById("<%= checkTipoEntidadPre.ClientID %>");
            var ddlEps = document.getElementById("<%= ddlEps.ClientID %>");
            var txtEps = document.getElementById("<%= txtEps.ClientID %>");        
            var checkIncapacidad = document.getElementById("<%= checkIncapacidad.ClientID %>");
            var checkLicenMaternidad = document.getElementById("<%= checkLicenMaternidad.ClientID %>");
            var checkLicenPaternidad = document.getElementById("<%= checkLicenPaternidad.ClientID %>");
            var checkAcciTransitoSi = document.getElementById("<%= checkAcciTransitoSi.ClientID %>");
            var checkAcciTransitoNo = document.getElementById("<%= checkAcciTransitoNo.ClientID %>");
            var txtFecInicia = document.getElementById("<%= txtFecInicia.ClientID %>");
            var txtFecFinal = document.getElementById("<%= txtFecFinal.ClientID %>");
            var txtDiagnostico = document.getElementById("<%= txtDiagnostico.ClientID %>");
            var divIncapMedica = document.getElementById("<%= divIncapMedica.ClientID %>");
            var divRegisAtencion = document.getElementById("<%= divRegisAtencion.ClientID %>");
            var divFotoCedula = document.getElementById("<%= divFotoCedula.ClientID %>");
            var divRegisCivil = document.getElementById("<%= divRegisCivil.ClientID %>");
            var divFurip = document.getElementById("<%= divFurip.ClientID %>"); 
            var divLicenMadre = document.getElementById("<%= divLicenMadre.ClientID %>"); 
            var fileIncapMedica = document.getElementById("<%= fileIncapMedica.ClientID %>");
            var fileRegisAtencion = document.getElementById("<%= fileRegisAtencion.ClientID %>");
            var fileFotoCedula = document.getElementById("<%= fileFotoCedula.ClientID %>");
            var fileRegisCivil = document.getElementById("<%= fileRegisCivil.ClientID %>");
            var fileFurip = document.getElementById("<%= fileFurip.ClientID %>");
            var fileLicenMadre = document.getElementById("<%= fileLicenMadre.ClientID %>");
            var btnEnviar = document.getElementById("<%= btnEnviar.ClientID %>");


            var valid = true;

            errorTipoEntidad.style.display = 'none';
            errorEps.style.display = 'none';
            errorTxtEps.style.display = 'none';
            errorTipoIncap.style.display = 'none';
            errorAcciTransito.style.display = 'none';
            errorFecInicia.style.display = 'none';
            errorFecFinal.style.display = 'none';
            errorFecIniMayor.style.display = 'none';
            errorDiagnostico.style.display = "none";
            errorIncapMedica.style.display = "none";
            errorFormatoIncMed.style.display = "none";
            errorRegisAtencion.style.display = "none";
            errorFormatoRegAte.style.display = "none";
            errorFotoCedula.style.display = "none";
            errorFormatoFotCed.style.display = "none";
            errorRegisCivil.style.display = "none";
            errorFormatoRegCiv.style.display = "none";
            errorFurip.style.display = "none";
            errorFormatoFurip.style.display = "none";
            errorLicenMadre.style.display = "none";
            errorFormatoLicenMadre.style.display = "none";

            try {
                valid = valNumIdentificacion();
            } catch (error) {
                valid = false;
            }

            try {
                if (checkTipoEntidadEps.checked || checkTipoEntidadPre.checked) {
                    if (ddlEps.value.trim() === 'Sin definir') {
                        errorEps.style.display = 'block';
                        valid = false;
                    } else if (ddlEps.value.trim() === 'Otra eps que no está en el listado') {
                        if (txtEps.value.trim() === '') {
                            errorTxtEps.style.display = 'block';
                            valid = false;
                        }
                    }
                } else if (!checkTipoEntidadEps.checked && !checkTipoEntidadPre.checked) {
                    errorTipoEntidad.style.display = 'block';
                    valid = false;
                }
            } catch (error) {
                valid = false;
            }


            try {
                if (checkIncapacidad.checked && !checkLicenMaternidad.checked && !checkLicenPaternidad.checked || !checkIncapacidad.checked && checkLicenMaternidad.checked && !checkLicenPaternidad.checked || !checkIncapacidad.checked && !checkLicenMaternidad.checked && checkLicenPaternidad.checked) {
                    if (checkIncapacidad.checked) {
                        if (checkAcciTransitoSi.checked && !checkAcciTransitoNo.checked) {

                        } else if (!checkAcciTransitoSi.checked && checkAcciTransitoNo.checked) {

                        } else {
                            valid = false;
                            errorAcciTransito.style.display = 'block';
                        }
                    } else if (checkLicenMaternidad.checked) {

                    } else if (checkLicenPaternidad.checked) {

                    } else {
                        valid = false;
                        errorTipoIncap.style.display = 'block';
                    }
                } else {
                    valid = false;
                    errorTipoIncap.style.display = 'block';
                }
            } catch (error) {
                valid = false;
            }

            try {
                if (txtFecInicia.value.trim() === "") {
                    valid = false;
                    errorFecInicia.style.display = 'block';
                } else {
                    fechaInicia = new Date(txtFecInicia.value.trim());
                }
            } catch (error) {
                errorFecInicia.style.display = 'block';
                valid = false;
            }

            try {
                if (txtFecFinal.value.trim() === "") {
                    valid = false;
                    errorFecFinal.style.display = 'block';
                } else {
                    fechaFinal = new Date(txtFecFinal.value.trim());
                }
            } catch (error) {
                errorFecFinal.style.display = 'block';
                valid = false;
            }

            try {
                if (fechaInicia !== "" && fechaFinal !== "") {
                    if (fechaFinal < fechaInicia) {
                        errorFecIniMayor.style.display = 'block';
                        valid = false;
                    }
                } else {
                    if (fechaInicia === "") {
                        errorFecInicia.style.display = 'block';
                    }
                    if (fechaFinal === "") {
                        errorFecFinal.style.display = 'block';
                    }
                }
            } catch (error) {
                valid = false;
            }

            try {
                if (txtDiagnostico.value.length > 4) {
                    errorDiagnostico.style.display = "block";
                    valid = false;
                }
            } catch (error) {
                valid = false;
            }

            try {
                if (checkIncapacidad.checked) {
                    if (checkAcciTransitoSi.checked) {
                        /* Obligatorio */
                        if (fileIncapMedica.files.length > 0) {
                            if (fileIncapMedica.value.endsWith(".pdf")) {
                            } else {
                                fileIncapMedica.value = "";
                                errorFormatoIncMed.style.display = "block";
                                valid = false;
                            }
                        } else {
                            errorIncapMedica.style.display = "block";
                            valid = false;
                        }
                        /* Opcional */
                        if (fileRegisAtencion.files.length > 0) {
                            if (fileRegisAtencion.value.endsWith(".pdf")) {
                            } else {
                                fileRegisAtencion.value = "";
                                errorFormatoRegAte.style.display = "block";
                                valid = false;
                            }
                        }
                        if (fileFotoCedula.files.length > 0) {
                            if (fileFotoCedula.value.endsWith(".pdf")) {
                            } else {
                                fileFotoCedula.value = "";
                                errorFormatoFotCed.style.display = "block";
                                valid = false;
                            }
                        }
                        if (fileFurip.files.length > 0) {
                            if (fileFurip.value.endsWith(".pdf")) {
                            } else {
                                fileFurip.value = "";
                                errorFormatoFurip.style.display = "block";
                                valid = false;
                            }
                        }
                    } else if (checkAcciTransitoNo.checked) {
                        /* Obligatorio */
                        if (fileIncapMedica.files.length > 0) {
                            if (fileIncapMedica.value.endsWith(".pdf")) {
                            } else {
                                fileIncapMedica.value = "";
                                errorFormatoIncMed.style.display = "block";
                                valid = false;
                            }
                        } else {
                            errorIncapMedica.style.display = "block";
                            valid = false;
                        }
                        /* Opcional */
                        if (fileFotoCedula.files.length > 0) {
                            if (fileFotoCedula.value.endsWith(".pdf")) {
                            } else {
                                fileFotoCedula.value = "";
                                errorFormatoFotCed.style.display = "block";
                                valid = false;
                            }
                        }
                        if (fileRegisAtencion.files.length > 0) {
                            if (fileRegisAtencion.value.endsWith(".pdf")) {
                            } else {
                                fileRegisAtencion.value = "";
                                errorFormatoRegAte.style.display = "block";
                                valid = false;
                            }
                        }

                    }
                } else if (checkLicenMaternidad.checked) {
                    /* Obligatorio */
                    if (fileIncapMedica.files.length > 0) {
                        if (fileIncapMedica.value.endsWith(".pdf")) {
                        } else {
                            fileIncapMedica.value = "";
                            errorFormatoIncMed.style.display = "block";
                            valid = false;
                        }
                    } else {
                        errorIncapMedica.style.display = "block";
                        valid = false;
                    }
                    if (fileRegisAtencion.files.length > 0) {
                        if (fileRegisAtencion.value.endsWith(".pdf")) {
                        } else {
                            fileRegisAtencion.value = "";
                            errorFormatoRegAte.style.display = "block";
                            valid = false;
                        }
                    } else {
                        errorRegisAtencion.style.display = "block";
                        valid = false;
                    }
                    /* Opcional */
                    if (fileRegisCivil.files.length > 0) {
                        if (fileRegisCivil.value.endsWith(".pdf")) {
                        } else {
                            fileRegisCivil.value = "";
                            errorFormatoRegCiv.style.display = "block";
                            valid = false;
                        }
                    }
                    if (fileFotoCedula.files.length > 0) {
                        if (fileFotoCedula.value.endsWith(".pdf")) {
                        } else {
                            fileFotoCedula.value = "";
                            errorFormatoFotCed.style.display = "block";
                            valid = false;
                        }
                    }
                } else if (checkLicenPaternidad.checked) {
                    /* Obligatorio */
                    if (fileRegisCivil.files.length > 0) {
                        if (fileRegisCivil.value.endsWith(".pdf")) {
                        } else {
                            fileRegisCivil.value = "";
                            errorFormatoRegCiv.style.display = "block";
                            valid = false;
                        }
                    } else {
                        errorRegisCivil.style.display = "block";
                        valid = false;
                    }
                    /* Opcional */
                    if (fileFotoCedula.files.length > 0) {
                        if (fileFotoCedula.value.endsWith(".pdf")) {
                        } else {
                            fileFotoCedula.value = "";
                            errorFormatoFotCed.style.display = "block";
                            valid = false;
                        }
                    }
                    if (fileLicenMadre.files.length > 0) {
                        if (fileLicenMadre.value.endsWith(".pdf")) {
                        } else {
                            fileLicenMadre.value = "";
                            errorFormatoLicenMadre.style.display = "block";
                            valid = false;
                        }
                    }
                }
            } catch (error) {
                valid = false;
            }
            
            return valid;

        };   

        function validarArchivo(input, errorUno, errorDos, errorTres) {
            var archivo = input.files[0];

            errorUno.style.display = "none";
            errorDos.style.display = "none";
            errorTres.style.display = "none";

            if (archivo) {
                if (archivo.type === "application/pdf") {
                    if (archivo.size <= 0) {
                        errorTres.style.display = "block";
                        input.value = "";
                    }
                } else {
                    errorUno.style.display = "block";
                    input.value = ""; 
                }
            }
        }

        function checkTipoIncap(idCheckDisabled) {
            var checkIncap = document.getElementById("<%= checkIncapacidad.ClientID %>");
            var checkLicenMater = document.getElementById("<%= checkLicenMaternidad.ClientID %>");
            var checkLicenPater = document.getElementById("<%= checkLicenPaternidad.ClientID %>");
            var divAcciTransito = document.getElementById("<%= divAcciTransito.ClientID %>");
            var divAcciTransitoSi = document.getElementById("<%= divAcciTransitoSi.ClientID %>");
            var divAcciTransitoNo = document.getElementById("<%= divAcciTransitoNo.ClientID %>");
            var checkAcciTransitoSi = document.getElementById("<%= checkAcciTransitoSi.ClientID %>");
            var checkAcciTransitoNo = document.getElementById("<%= checkAcciTransitoNo.ClientID %>");

            var divIncapMedica = document.getElementById("<%= divIncapMedica.ClientID %>");
            var divRegisAtencion = document.getElementById("<%= divRegisAtencion.ClientID %>");
            var divFotoCedula = document.getElementById("<%= divFotoCedula.ClientID %>");
            var divRegisCivil = document.getElementById("<%= divRegisCivil.ClientID %>");
            var divFurip = document.getElementById("<%= divFurip.ClientID %>"); 
            var divLicenMadre = document.getElementById("<%= divLicenMadre.ClientID %>");

            var campoValido = true;

            if (idCheckDisabled === "Incapacidad") {
                checkIncap.checked = true;
                checkLicenMater.checked = false;
                checkLicenPater.checked = false;

                divAcciTransito.style.display = "block";
                divAcciTransitoSi.style.display = "block";
                divAcciTransitoNo.style.display = "block";

                checkAcciTransitoSi.checked = false;
                checkAcciTransitoNo.checked = false;

                divIncapMedica.style.display = "none";
                divRegisAtencion.style.display = "none";
                divFotoCedula.style.display = "none";
                divRegisCivil.style.display = "none";
                divFurip.style.display = "none";
                divLicenMadre.style.display = "none";

            } else if (idCheckDisabled === "licenMater") {
                checkIncap.checked = false;
                checkLicenMater.checked = true;
                checkLicenPater.checked = false;

                divAcciTransito.style.display = "none";
                divAcciTransitoSi.style.display = "none";
                divAcciTransitoNo.style.display = "none";

                divIncapMedica.style.display = "block";
                divRegisAtencion.style.display = "block";
                divFotoCedula.style.display = "block";
                divRegisCivil.style.display = "block";
                divFurip.style.display = "none";
                divLicenMadre.style.display = "none";

            } else if (idCheckDisabled === "licenPater") {
                checkLicenMater.checked = false;
                checkIncap.checked = false;
                checkLicenPater.checked = true;

                divAcciTransito.style.display = "none";
                divAcciTransitoSi.style.display = "none";
                divAcciTransitoNo.style.display = "none";

                divIncapMedica.style.display = "none";
                divRegisAtencion.style.display = "none";
                divLicenMadre.style.display = "block";
                divFotoCedula.style.display = "block";
                divRegisCivil.style.display = "block";
                divFurip.style.display = "none";

            } else {
                campoValido = false;
            }

            return campoValido;
        };

        function checkAccTransi(idCheckDisabled) {

            var ddlEps = document.getElementById("<%= ddlEps.ClientID %>");
            var checkTipoEntidadEps = document.getElementById("<%= checkTipoEntidadEps.ClientID %>"); 
            var checkTipoEntidadPre = document.getElementById("<%= checkTipoEntidadPre.ClientID %>");

            var checkNo = document.getElementById("<%= checkAcciTransitoNo.ClientID %>");
            var checkSi = document.getElementById("<%= checkAcciTransitoSi.ClientID %>");

            var divIncapMedica = document.getElementById("<%= divIncapMedica.ClientID %>");
            var divRegisAtencion = document.getElementById("<%= divRegisAtencion.ClientID %>");
            var divFotoCedula = document.getElementById("<%= divFotoCedula.ClientID %>");
            var divRegisCivil = document.getElementById("<%= divRegisCivil.ClientID %>");
            var divFurip = document.getElementById("<%= divFurip.ClientID %>"); 
            var divLicenMadre = document.getElementById("<%= divLicenMadre.ClientID %>");

            if (idCheckDisabled === "Si") {
                checkSi.checked = true;
                checkNo.checked = false;

                divIncapMedica.style.display = "block";
                divRegisAtencion.style.display = "block";
                divFotoCedula.style.display = "block";
                divRegisCivil.style.display = "none";
                divFurip.style.display = "block";
                divLicenMadre.style.display = "none";

            } else if (idCheckDisabled === "No") {
                checkSi.checked = false;
                checkNo.checked = true;

                divIncapMedica.style.display = "block";
                divRegisAtencion.style.display = "block";
                divFotoCedula.style.display = "block";
                divRegisCivil.style.display = "none";
                divFurip.style.display = "none";
                divLicenMadre.style.display = "none";

            }  
        };

        function checkTipoEntidad(idCheckDisabled) {
            if (idCheckDisabled === "Eps") { 
                var ddlEps = document.getElementById("<%= ddlEps.ClientID %>");
                var linkText = document.getElementById("<%= linkText.ClientID %>"); 
                var linkFinal = document.getElementById("<%= linkFinal.ClientID %>"); 
                var checkTipoEntidadEps = document.getElementById("<%= checkTipoEntidadEps.ClientID %>");
                var checkTipoEntidadPre = document.getElementById("<%= checkTipoEntidadPre.ClientID %>");
                var mitFilaEps = document.getElementById("<%= mitFilaEps.ClientID %>");
                var mitFilaTxtEps = document.getElementById("<%= mitFilaTxtEps.ClientID %>");

                checkTipoEntidadEps.checked = true;
                checkTipoEntidadPre.checked = false;

                mitFilaEps.style.display = "block";
                mitFilaTxtEps.style.display = "none";
                linkText.style.display = "none";
                linkFinal.style.display = "none";
                //mitFilaTxtEps.style.display = "block";

                if (ddlEps.value.trim() === "Aliansalud") {
                    linkText.style.display = "block";
                    linkFinal.style.display = "block";
                    linkFinal.href = "https://www.aliansalud.com.co/Paginas/Preguntas-Frecuentes/Prestaciones-Economicas.aspx#:~:text=%C2%BFQu%C3%A9%20soportes%20debo%20radicar%20para,fecha%20del%20nacimiento%20del%20menor";
                } else if (ddlEps.value.trim() === "Mutual ser") {
                    linkText.style.display = "block";
                    linkFinal.style.display = "block";
                    linkFinal.href = "https://www.mutualser.com/ser-aportante/prestaciones-economicas/";
                } else if (ddlEps.value.trim() === "Eps sura") {
                    linkText.style.display = "block";
                    linkFinal.style.display = "block";
                    linkFinal.href = "https://www.epssura.com/asesores-comerciales-menupublicos-30/199-incapacidades/1956-que-documentos-debo-adjuntar-para-la-transcripcion";
                } else if (ddlEps.value.trim() === "Sanitas") {
                    linkText.style.display = "block";
                    linkFinal.style.display = "block";
                    linkFinal.href = "https://www.epssanitas.com/usuarios/web/nuevo-portal-eps/incapacidades-y-licencias#gsc.tab=0";
                } else if (ddlEps.value.trim() === "Compensar") {
                    linkText.style.display = "block";
                    linkFinal.style.display = "block";
                    linkFinal.href = "https://corporativo.compensar.com/salud/compensar-eps/incapacidades-licencias#incap-cont-2";
                } else if (ddlEps.value.trim() === "Servicio occidental de salud s.o.s.") {
                    linkText.style.display = "block";
                    linkFinal.style.display = "block";
                    linkFinal.href = "https://www.sos.com.co/boletin-informativo-sobre-prestaciones-economicas-para-los-aportantes/#:~:text=Licencia%20de%20paternidad%3A%20es%20de,de%20salud%20de%20la%20paciente";
                } else if (ddlEps.value.trim() === "Coosalud") {
                    linkText.style.display = "block";
                    linkFinal.style.display = "block";
                    linkFinal.href = "https://coosalud.com/empleadores/";
                } else if (ddlEps.value.trim() === "Famisanar") {
                    linkText.style.display = "block";
                    linkFinal.style.display = "block";
                    linkFinal.href = "https://www.famisanar.com.co/afiliados/pbs/licencias-incapacidades-medicas#:~:text=Incapacidad%20por%20enfermedad%20general&text=Carta%20del%20Fondo%20de%20Pensiones,donde%20soporten%20las%20incapacidades%20expedidas";
                } else if (ddlEps.value.trim() === "Salud total") {
                    linkText.style.display = "block";
                    linkFinal.style.display = "block";
                    linkFinal.href = "https://saludtotal.com.co/wp-content/uploads/2021/08/Radicar_Incapacidades_PDF.pdf";
                } else if (ddlEps.value.trim() === "Fosyga") {
                    linkText.style.display = "block";
                    linkFinal.style.display = "block";
                    linkFinal.href = "https://www.adres.gov.co/VUD/Paginas/reconocimiento-de-prestacion-economica.aspx";
                } else if (ddlEps.value.trim() === "Nueva eps") {
                    linkText.style.display = "block";
                    linkFinal.style.display = "block";
                    linkFinal.href = "https://www.nuevaeps.com.co/personas/tipos-licencias-incapacidades";
                } else if (ddlEps.value.trim() === "Salud bolivar eps") {
                    linkText.style.display = "block";
                    linkFinal.style.display = "block";
                    linkFinal.href = "https://www.saludbolivareps.com/empresas/incapacidad-de-origen-comun";
                } else if (ddlEps.value.trim() === "Otra eps que no está en el listado") {
                    txtEps.value = '';
                    mitFilaTxtEps.style.display = "block";
                } 


            } else if (idCheckDisabled === "Pre") { 
                var checkTipoEntidadEps = document.getElementById("<%= checkTipoEntidadEps.ClientID %>");
                var checkTipoEntidadPre = document.getElementById("<%= checkTipoEntidadPre.ClientID %>");
                var mitFilaEps = document.getElementById("<%= mitFilaEps.ClientID %>");
                var mitFilaTxtEps = document.getElementById("<%= mitFilaTxtEps.ClientID %>");
                var linkText = document.getElementById("<%= linkText.ClientID %>"); 
                var linkFinal = document.getElementById("<%= linkFinal.ClientID %>");

                checkTipoEntidadEps.checked = false;
                checkTipoEntidadPre.checked = true;

                mitFilaEps.style.display = "block";
                linkText.style.display = "none";
                linkFinal.style.display = "none";
                mitFilaTxtEps.style.display = "none";
            }
        };

        function seleccionEps() {
            var ddlEps = document.getElementById("<%= ddlEps.ClientID %>");
            var linkText = document.getElementById("<%= linkText.ClientID %>"); 
            var linkFinal = document.getElementById("<%= linkFinal.ClientID %>"); 
            var mitFilaTxtEps = document.getElementById("<%= mitFilaTxtEps.ClientID %>"); 
            var txtEps = document.getElementById("<%= txtEps.ClientID %>"); 
            var checkIncap = document.getElementById("<%= checkIncapacidad.ClientID %>");
            var checkLicenMater = document.getElementById("<%= checkLicenMaternidad.ClientID %>");
            var checkAcciTransitoNo = document.getElementById("<%= checkAcciTransitoNo.ClientID %>");
            linkText.style.display = "none"; 
            linkFinal.style.display = "none";
            mitFilaTxtEps.style.display = "none";

            if (ddlEps.value.trim() === "Aliansalud") {
                linkText.style.display = "block";
                linkFinal.style.display = "block";
                linkFinal.href = "https://www.aliansalud.com.co/Paginas/Preguntas-Frecuentes/Prestaciones-Economicas.aspx#:~:text=%C2%BFQu%C3%A9%20soportes%20debo%20radicar%20para,fecha%20del%20nacimiento%20del%20menor";
            } else if (ddlEps.value.trim() === "Mutual ser") {
                linkText.style.display = "block";
                linkFinal.style.display = "block";
                linkFinal.href = "https://www.mutualser.com/ser-aportante/prestaciones-economicas/";
            } else if (ddlEps.value.trim() === "Eps sura") {
                linkText.style.display = "block";
                linkFinal.style.display = "block";
                linkFinal.href = "https://www.epssura.com/asesores-comerciales-menupublicos-30/199-incapacidades/1956-que-documentos-debo-adjuntar-para-la-transcripcion";   
            } else if (ddlEps.value.trim() === "Sanitas") {
                linkText.style.display = "block";
                linkFinal.style.display = "block";
                linkFinal.href = "https://www.epssanitas.com/usuarios/web/nuevo-portal-eps/incapacidades-y-licencias#gsc.tab=0";
            } else if (ddlEps.value.trim() === "Compensar") {
                linkText.style.display = "block";
                linkFinal.style.display = "block";
                linkFinal.href = "https://corporativo.compensar.com/salud/compensar-eps/incapacidades-licencias#incap-cont-2";
            } else if (ddlEps.value.trim() === "Servicio occidental de salud s.o.s.") {
                linkText.style.display = "block";
                linkFinal.style.display = "block";
                linkFinal.href = "https://www.sos.com.co/boletin-informativo-sobre-prestaciones-economicas-para-los-aportantes/#:~:text=Licencia%20de%20paternidad%3A%20es%20de,de%20salud%20de%20la%20paciente";
            } else if (ddlEps.value.trim() === "Coosalud") {
                linkText.style.display = "block";
                linkFinal.style.display = "block";
                linkFinal.href = "https://coosalud.com/empleadores/";
            } else if (ddlEps.value.trim() === "Famisanar") {
                linkText.style.display = "block";
                linkFinal.style.display = "block";
                linkFinal.href = "https://www.famisanar.com.co/afiliados/pbs/licencias-incapacidades-medicas#:~:text=Incapacidad%20por%20enfermedad%20general&text=Carta%20del%20Fondo%20de%20Pensiones,donde%20soporten%20las%20incapacidades%20expedidas";
            } else if (ddlEps.value.trim() === "Salud total") {
                linkText.style.display = "block";
                linkFinal.style.display = "block";
                linkFinal.href = "https://saludtotal.com.co/wp-content/uploads/2021/08/Radicar_Incapacidades_PDF.pdf";
            } else if (ddlEps.value.trim() === "Fosyga") {
                linkText.style.display = "block";
                linkFinal.style.display = "block";
                linkFinal.href = "https://www.adres.gov.co/VUD/Paginas/reconocimiento-de-prestacion-economica.aspx";
            } else if (ddlEps.value.trim() === "Nueva eps") {
                linkText.style.display = "block";
                linkFinal.style.display = "block";
                linkFinal.href = "https://www.nuevaeps.com.co/personas/tipos-licencias-incapacidades";
            } else if (ddlEps.value.trim() === "Salud bolivar eps") {
                linkText.style.display = "block";
                linkFinal.style.display = "block";
                linkFinal.href = "https://www.saludbolivareps.com/empresas/incapacidad-de-origen-comun";
            } else if (ddlEps.value.trim() === "Otra eps que no está en el listado") {
                txtEps.value = '';
                mitFilaTxtEps.style.display = "block";
            } 
        };

        function valiDiagnostico(){
            var txtDiagnostico = document.getElementById("<%= txtDiagnostico.ClientID %>");

            if (txtDiagnostico.value.length > 4) {
                errorDiagnostico.style.display = "block";
                campoValido = false;
            } else {
                errorDiagnostico.style.display = "none";
            }
        };
        
    </script>

    
</head>
<body>
    
    <form id="form1" runat="server" class="container">
        <div class="header">
            <asp:Image ID="imgLogo" CssClass="imgLogo" runat="server" ImageUrl="~/Imagenes/emp/emp_sanignacio.png" />
        </div>
        <h3 class="text-center">Radicación de su incapacidad</h3>
        <div class="form-group">
            <asp:Panel ID="mitFilaNumIdent" Runat="server" CssClass="mitadFila"  >
                <label for="txtNumIdentificacion">Número de identificación:</label>
                <asp:TextBox ID="txtNumIdentificacion" runat="server" CssClass="ingresoDatos" type="text" /> 
                <asp:Label ID="lblNombre" runat="server" Text="Nombre:" style="text-align: left;padding-right: 10px;margin-bottom: 5px;display: block;font-weight: bold;font-size: 13px;" Visible="False"/>
                <asp:TextBox ID="txtNombre" runat="server" CssClass="ingresoDatos" Enabled="false" Visible="False"/>
            </asp:Panel>
            
            <asp:Panel ID="mitFilaTipoEntidad" Runat="server" CssClass="mitadFila" Visible="False">
                <label id="lblTipoEntidad">Seleccione el tipo de entidad médica que lo atendió:</label>
                <div class="checkbox-container">
                    <asp:CheckBox ID="checkTipoEntidadEps" CssClass="editado-checkbox" runat="server" Text="EPS" onchange="checkTipoEntidad('Eps')" />
                </div>
                <div class="checkbox-container">
                    <asp:CheckBox ID="checkTipoEntidadPre" CssClass="editado-checkbox" runat="server" Text="Medicina prepagada" onchange="checkTipoEntidad('Pre')" />
                </div>
                <p id="errorTipoEntidad" class="errorText" style="display: none;" >El tipo de entidad es obligatorio</p>
            </asp:Panel>
        </div>
        <p id="errorNumIdent" class="errorText" style="display: none;" >El número de identificación es obligatorio</p>
        <p id="errorNumIdentTipo" class="errorText" style="display: none;" >El número de identificación es numérico</p>
        <asp:Panel ID="pnlMayor" runat="server" Visible="False">

       <div class="form-group" >
            <asp:Panel ID="mitFilaEps" Runat="server" CssClass="mitadFila" style="display: none;" >
                <label for="ddlEps">Seleccione su EPS:</label>
                <asp:DropDownList class="seleccion" ID="ddlEps" runat="server" CssClass="ingresoDatos" onchange="seleccionEps()" />
                <p id="errorEps" class="errorText" style="display: none;" >La selección de EPS es obligatoria</p>
            </asp:Panel>
            <asp:Panel ID="mitFilaTxtEps" Runat="server" CssClass="mitadFila" style="display: none;" >
                <label for="txtEps">Escriba su EPS:</label>
                <asp:TextBox ID="txtEps" runat="server" CssClass="ingresoDatos" />
                <p id="errorTxtEps" class="errorText" style="display: none;" >El nombre de la EPS es obligatorio</p>
            </asp:Panel>
        </div>

        <div class="form-group">
            <div class="mitadFila" >
                <label id="lblTipoIncapacidad">Seleccione el trámite a realizar:</label>
                <div class="checkbox-container">
                    <asp:CheckBox ID="checkIncapacidad" CssClass="editado-checkbox" runat="server" Text="Incapacidad" onchange="checkTipoIncap('Incapacidad')" />
                </div>
                <div class="checkbox-container">
                    <asp:CheckBox ID="checkLicenMaternidad" CssClass="editado-checkbox" runat="server" Text="Licencia de Maternidad" onchange="checkTipoIncap('licenMater')" />
                </div>
                <div class="checkbox-container">
                    <asp:CheckBox ID="checkLicenPaternidad" CssClass="editado-checkbox" runat="server" Text="Licencia de Paternidad" onchange="checkTipoIncap('licenPater')" />
                </div>
                <p id="errorTipoIncap" class="errorText" style="display: none;" >El tipo de incapacidad es obligatorio</p>
            </div>
            <div class="mitadFila" >
                <asp:Panel ID="divAcciTransito" Runat="server" CssClass="checkbox-container" style="display: none;" >
                    <asp:Label ID="lblAcciTransito" style="display: block;font-weight: bold;font-size: 13px;" runat="server" Text="¿Es un accidente de transito? Seleccione una:" />
                </asp:Panel>
                <asp:Panel ID="divAcciTransitoSi" Runat="server" CssClass="checkbox-container" style="display: none;" >
                    <asp:CheckBox ID="checkAcciTransitoSi" CssClass="editado-checkbox" runat="server" onchange="checkAccTransi('Si')"  />
                    <asp:Label ID="txtAcciTransitoSi" style="font-size: 13px;line-height: 26px;font-weight: normal;" runat="server" Text="Si" />
                </asp:Panel>
                <asp:Panel ID="divAcciTransitoNo" Runat="server" CssClass="checkbox-container" style="display: none;" >
                    <asp:CheckBox ID="checkAcciTransitoNo" CssClass="editado-checkbox" runat="server" onchange="checkAccTransi('No')" />
                    <asp:Label ID="txtAcciTransitoNo" style="font-size: 13px;line-height: 26px;font-weight: normal;" runat="server" Text="No" />
                </asp:Panel>
                <p id="errorAcciTransito" class="errorText" style="display: none;" >La selección del accidente de transito es obligatoria</p>
            </div>
        </div>
        
        <div class="form-group">
            <div class="mitadFila" >
                <label for="txtFecInicia">Fecha que inicia la incapacidad:</label>
                <asp:TextBox ID="txtFecInicia" runat="server" CssClass="ingresoDatos" type="date" onchange="calcularDias()" />
                <p id="errorFecInicia" class="errorText" style="display: none;" >La fecha que inicia es obligatoria</p>
                <p id="errorFecIniMayor" class="errorText" style="display: none;" >La fecha que inicia debe ser menor a la final</p>
            </div><br />
            <div class="mitadFila" >
                <label for="txtFecFinal">Fecha que finaliza la incapacidad:</label>
                <asp:TextBox ID="txtFecFinal" runat="server" CssClass="ingresoDatos" type="date" onchange="calcularDias();"  />
                <p id="errorFecFinal" class="errorText" style="display: none;" >La1 fecha que finaliza es obligatoria</p>
            </div>
            <div class="mitadFila" >
                <label for="txtDias">Número de días de la incapacidad:</label>
                <asp:TextBox ID="txtDias" runat="server" CssClass="ingresoDatos" Enabled="false" />
            </div>
            <div class="mitadFila" >
                <label for="txtDiagnostico">Código del diagnóstico:</label>
                <asp:TextBox ID="txtDiagnostico" runat="server" CssClass="ingresoDatos" maxlength="4" oninput="valiDiagnostico();" onkeyup="this.value = this.value.toUpperCase();" />
                <label style="font-size: 13px;line-height: 26px;font-weight: normal;" for="txtDiagnostico">El código es opcional</label>
                <p id="errorDiagnostico" class="errorText" style="display: none;" >El diagnóstico debe tener solo 4 caracteres</p>
            </div>
        </div>
        <h4 class="text-center">Archivos requeridos en formato PDF</h4>
        <div class="form-group">
            <asp:Label ID="linkText" style="display: none; font-size: 13px;line-height: 26px;font-weight: normal;" runat="server" Text="Conozca los requisitos de su EPS en el siguiente enlace:   " />
            <asp:HyperLink ID="linkFinal" style="display: none; font-size: 13px;line-height: 26px;font-weight: normal;" runat="server" Text="Portal web" />
        </div>
        <asp:Panel ID="divIncapMedica" Runat="server" style="display: none;" >
            <div class="form-group">
                <label class="fileLabel">Incapacidad / licencia médica:</label>
                <asp:FileUpload ID="fileIncapMedica" runat="server" CssClass="fileEntrada" accept=".pdf" onchange="validarArchivo(this,errorFormatoIncMed,errorIncapMedica,errorPesoIncMed)" />
            </div>
            <p id="errorIncapMedica" class="errorText" style="display: none;" >La incapacidad médica es obligatoria</p>
            <p id="errorFormatoIncMed" class="errorText" style="display: none;" >El archivo solo debe tener formato PDF</p>
            <p id="errorPesoIncMed" class="errorText" style="display: none;" >El archivo en formato PDF debe pesar más de 0 KB</p>
        </asp:Panel>
        <asp:Panel ID="divLicenMadre" Runat="server" style="display: none;" >
            <div class="form-group">
                <label class="fileLabel">Licencia médica (Madre):</label>
                <asp:FileUpload ID="fileLicenMadre" runat="server" CssClass="fileEntrada" accept=".pdf" onchange="validarArchivo(this,errorFormatoLicenMadre,errorLicenMadre,errorPesoLicenMadre)" />
            </div>
            <p id="errorLicenMadre" class="errorText" style="display: none;" >La licencia médica (Madre) es obligatoria</p>
            <p id="errorFormatoLicenMadre" class="errorText" style="display: none;" >El archivo solo debe tener formato PDF</p>
            <p id="errorPesoLicenMadre" class="errorText" style="display: none;" >El archivo en formato PDF debe pesar más de 0 KB</p>
        </asp:Panel>
        <asp:Panel ID="divRegisAtencion" Runat="server" style="display: none;" >
            <div class="form-group">
                <label class="fileLabel">Resumén de atención:</label>
                <asp:FileUpload ID="fileRegisAtencion" runat="server" CssClass="fileEntrada" accept=".pdf" onchange="validarArchivo(this,errorFormatoRegAte,errorRegisAtencion,errorPesoRegAte)" />
            </div>
            <p id="errorRegisAtencion" class="errorText" style="display: none;" >El resumén de atención es obligatorio</p>
            <p id="errorFormatoRegAte" class="errorText" style="display: none;" >El archivo solo debe tener formato PDF</p>
            <p id="errorPesoRegAte" class="errorText" style="display: none;" >El archivo en formato PDF debe pesar más de 0 KB</p>
        </asp:Panel>
        <asp:Panel ID="divRegisCivil" Runat="server" style="display: none;" >
            <div class="form-group">
                <label class="fileLabel">Registro civil de nacimiento:</label>
                <asp:FileUpload ID="fileRegisCivil" runat="server" CssClass="fileEntrada" accept=".pdf" onchange="validarArchivo(this,errorFormatoRegCiv,errorRegisCivil,errorPesoRegCiv)" />  
            </div>
            <p id="errorRegisCivil" class="errorText" style="display: none;" >El registro civil del nacido es obligatorio</p>
            <p id="errorFormatoRegCiv" class="errorText" style="display: none;" >El archivo solo debe tener formato PDF</p>
            <p id="errorPesoRegCiv" class="errorText" style="display: none;" >El archivo en formato PDF debe pesar más de 0 KB</p>
        </asp:Panel>
        <asp:Panel ID="divFotoCedula" Runat="server" style="display: none;" >
            <div class="form-group">
                <label class="fileLabel">Fotocopia cédula:</label>
                <asp:FileUpload ID="fileFotoCedula" runat="server" CssClass="fileEntrada" accept=".pdf" onchange="validarArchivo(this,errorFormatoFotCed,errorFotoCedula,errorPesoFotCed)" />
            </div>
            <p id="errorFotoCedula" class="errorText" style="display: none;" >La fotocopia de cédula es obligatoria</p>
            <p id="errorFormatoFotCed" class="errorText" style="display: none;" >El archivo solo debe tener formato PDF</p>
            <p id="errorPesoFotCed" class="errorText" style="display: none;" >El archivo en formato PDF debe pesar más de 0 KB</p>
        </asp:Panel>
        <asp:Panel ID="divFurip" Runat="server" style="display: none;" >
            <div class="form-group">
                <label class="fileLabel">Furips (Formulario de accidentes de tránsito):</label>
                <asp:FileUpload ID="fileFurip" runat="server" CssClass="fileEntrada" accept=".pdf" onchange="validarArchivo(this,errorFormatoFurip,errorFurip,errorPesoFurip)" />  
            </div>
            <p id="errorFurip" class="errorText" style="display: none;" >El registro civil del nacido es obligatorio</p>
            <p id="errorFormatoFurip" class="errorText" style="display: none;" >El archivo solo debe tener formato PDF</p>
            <p id="errorPesoFurip" class="errorText" style="display: none;" >El archivo en formato PDF debe pesar más de 0 KB</p>
        </asp:Panel>
        
        <p style="font-size: 11px;line-height: 26px;font-weight: normal;" >Nota: Los anteriores documentos son para dar cumplimiento al Decreto 1427 de 2022, así como sus normas complementarias.</p>
        <br />
        <div style="background-color:white">
            <asp:Label ID="errorValidacion" runat="server" CssClass="errorText" Visible="false" />
        </div>
        <br />
        <div class="text-center">
            <asp:Button ID="btnEnviar" runat="server" Text="Enviar" CssClass="botonEnviar" OnClientClick="return validarForm();" />
        </div>
        </asp:Panel>
        <asp:Panel ID="pnlConsulta" runat="server">
        <div class="text-center">
            <br />
            <asp:Label ID="lblMenConsulta" runat="server" Visible="false" style="font-size: 13px;line-height: 26px;font-weight: normal;" /><br /><br />
            <asp:Button ID="btnConsultar" runat="server" Text="Continuar" CssClass="botonEnviar" OnClientClick="return valNumIdentificacion();" />
            <br />
        </div>
        </asp:Panel>
    </form>

</body>
</html>

