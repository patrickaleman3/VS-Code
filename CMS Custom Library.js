// Open the File Contacts modal.
async function fileContactsModal() {
  const app = await elli.script.getObject("application");

  var modalOptions = {
    type: "form",
    size: "lg",
    name: "File Contacts",
    showFooter: true,
    formType: "STANDARD_FORM"
  };

  await app.openModal(modalOptions);
}

// Open the Conversation Log tool.
async function convoLogModal() {
  const app = await elli.script.getObject("application");

  var logOptions = {
    type: "STANDARD_TOOL",
    target: "Conversation Log"
  };

  await app.navigate(logOptions);
}

// Open the eForms landing page for the current loan.
async function eFormsModal() {
  const ln = await elli.script.getObject("loan");
  var lnNum = await ln.getField("364");
  var lnk = "https://empower.eforms.corp.int/landing/";
  var eform = lnk.concat(lnNum);

  window.open(eform);
}