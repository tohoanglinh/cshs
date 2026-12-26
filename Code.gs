/* ==========================================================================
   ENTRY POINT: Web App & HTML Template Loader
   ========================================================================== */

function doGet() {
  return HtmlService.createTemplateFromFile("Index")
    .evaluate()
    .setTitle("Hệ thống Quản lý CSHS")
    .addMetaTag("viewport", "width=device-width, initial-scale=1, viewport-fit=cover");
}

function include(filename) {
  return HtmlService.createTemplateFromFile(filename).evaluate().getContent();
}
