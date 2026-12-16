// Button click handlers.
function lEPage1_Button_click()      { openDisclosureForm("Loan Estimate Page 1"); }
function lEPage2_Button_click()      { openDisclosureForm("Loan Estimate Page 2"); }
function lEPage3_Button_click()      { openDisclosureForm("Loan Estimate Page 3"); }

function cDPage1_Button_click() { openDisclosureForm("Closing Disclosure Page 1"); }
function cDPage2_Button_click() { openDisclosureForm("Closing Disclosure Page 2"); }
function cDPage3_Button_click() { openDisclosureForm("Closing Disclosure Page 3"); }
function cDPage4_Button_click() { openDisclosureForm("Closing Disclosure Page 4"); }
function cDPage5_Button_click() { openDisclosureForm("Closing Disclosure Page 5"); }

// Open a standard form modal by name.
async function openDisclosureForm(formName) {
  var app = await elli.script.getObject("application");

  var modalOptions = {
    type: 'form',
    size: 'lg',
    name: formName,
    showFooter: true,
    formType: 'STANDARD_FORM'
  };

  await app.openModal(modalOptions);
}
