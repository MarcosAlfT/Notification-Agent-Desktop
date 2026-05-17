function doGet(e) {
  const token = e.parameter.token;
  const exportMode = e.parameter.export;

  if (!token || exportMode !== "csv") {
    return ContentService.createTextOutput("Solicitud invalida");
  }

  return ContentService
    .createTextOutput("EnvioId,ClienteId,Email,TipoRespuesta,Timestamp\n")
    .setMimeType(ContentService.MimeType.CSV);
}
