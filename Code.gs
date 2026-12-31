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

// Display only the active account. The effective user can be the script owner,
// so never substitute it when Google withholds the active user's email.
function cshsActiveUserEmail_() {
  try {
    var email = Session.getActiveUser().getEmail();
    return typeof email === 'string' ? email.trim() : '';
  } catch (e) {
    return '';
  }
}
