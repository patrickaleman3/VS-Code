// Recalculate the total when any check amount field changes.
function checkAmountField_change() { sumCheckAmounts(); }

// Write the total to the loan field on form close if it is not already set.
async function form_unload() {
  var totalTextBox = await elli.script.getObject("checkAmountTotal_TextBox");
  var totalRaw = await totalTextBox.value();
  var totalText = totalRaw == null ? "" : String(totalRaw).trim();
  var totalValue = totalText === "" ? 0 : Number(totalText.replace(/,/g, ""));

  if (isNaN(totalValue)) {
    return;
  }

  const loan = await elli.script.getObject("loan");
  await loan.setFields({
    "CUST07FV": totalValue.toFixed(2)
  });
}

// Sum all check amount fields and write the result to the total text box.
async function sumCheckAmounts() {
  var fieldIds = [
    "checkAmount1_TextBox",
    "checkAmount2_TextBox",
    "checkAmount3_TextBox",
    "checkAmount4_TextBox",
    "checkAmount5_TextBox",
    "checkAmount6_TextBox",
    "checkAmount7_TextBox",
    "checkAmount8_TextBox",
    "checkAmount9_TextBox",
    "checkAmount10_TextBox"
  ];

  var total = 0;

  for (var fieldId of fieldIds) {
    var control = await elli.script.getObject(fieldId);
    var rawValue = await control.value();
    var text = rawValue == null ? "" : String(rawValue).trim();

    if (text === "" || text === "0") {
      continue;
    }

    var numericValue = Number(text.replace(/,/g, ""));
    if (!isNaN(numericValue)) {
      total += numericValue;
    }
  }

  var totalTextBox = await elli.script.getObject("checkAmountTotal_TextBox");
  await totalTextBox.value(total.toFixed(2));

  return total;
}
