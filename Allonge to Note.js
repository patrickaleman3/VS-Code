// Resolve the API base URL from the environment field on the loan.
async function getApiBaseUrl() {
    const loan = await elli.script.getObject("loan");
    var envValue = await loan.getField("CX.ENVIRONMENT");
    var env = (envValue || "").toString().trim().toUpperCase();

    console.log("Environment:", envValue);

    if (env === "BE799814") {
        return "https://api.elliemae.com";
    }

    if (env === "TEBE11207254") {
        return "https://concept.api.elliemae.com";
    }
}

// Copy loan fields into the form controls.
async function copyLoanData_Button_click() {
  const ln = await elli.script.getObject("loan");

  var [lnNum, borr1, coborr1, borr2, coborr2, borr3, coborr3, addr, city, state, zip, noteDate, noteAmount] = await Promise.all([
    ln.getField("364"),
    ln.getField("1868"),
    ln.getField("1873"),
    ln.getField("CX.PAIR2.BORROWER.FULLNAME"),
    ln.getField("CX.PAIR2.COBORROWER.FULLNAME"),
    ln.getField("CX.PAIR3.BORROWER.FULLNAME"),
    ln.getField("CX.PAIR3.COBORROWER.FULLNAME"),
    ln.getField("11"),
    ln.getField("12"),
    ln.getField("14"),
    ln.getField("15"),
    ln.getField("L770"),
    ln.getField("2")
  ]);

  var [lnNumtb, borr1tb, coborr1tb, borr2tb, coborr2tb, borr3tb, coborr3tb, addrtb, citytb, statetb, ziptb, noteDatecal, noteAmounttb] = await Promise.all([
    elli.script.getObject("loanNumber_TextBox"),
    elli.script.getObject("borr1_TextBox"),
    elli.script.getObject("coBorr1_TextBox"),
    elli.script.getObject("borr2_TextBox"),
    elli.script.getObject("coBorr2_TextBox"),
    elli.script.getObject("borr3_TextBox"),
    elli.script.getObject("coBorr3_TextBox"),
    elli.script.getObject("propAddress_TextBox"),
    elli.script.getObject("propCity_TextBox"),
    elli.script.getObject("propState_TextBox"),
    elli.script.getObject("propZip_TextBox"),
    elli.script.getObject("noteDate_Calendar"),
    elli.script.getObject("noteAmt_TextBox")
  ]);

  await Promise.all([
    lnNumtb.value(lnNum),
    borr1tb.value(borr1),
    coborr1tb.value(coborr1),
    borr2tb.value(borr2),
    coborr2tb.value(coborr2),
    borr3tb.value(borr3),
    coborr3tb.value(coborr3),
    addrtb.value(addr),
    citytb.value(city),
    statetb.value(state),
    ziptb.value(zip),
    noteDatecal.value(noteDate),
    noteAmounttb.value(noteAmount)
  ]);
}

// Request an on-demand print of the Allonge to Note document.
async function printAllonge_Button_click() {
  const loan = await elli.script.getObject("loan");
  const http = await elli.script.getObject("http");
  const auth = await elli.script.getObject("auth");

  var printButton = await elli.script.getObject("printAllonge_Button");
  await printButton.disabled(true);

  var appIdBody = await loan.getCurrentApplication();
  var appId = appIdBody.id;
  console.log("App ID:", appId);

  var { access_token } = await auth.getAccessToken();

  if (!access_token) {
    throw new Error("Access token is undefined or empty.");
  }

  console.log("Access Token:", access_token);

  var loanId = await loan.getField("GUID");
  console.log("Loan GUID:", loanId);

  var apiBaseUrl = await getApiBaseUrl();

  try {
    var onDemand = await http.post(
      `${apiBaseUrl}/encompassdocs/v1/documentOrders/ondemand`,
      {
        entity: {
          entityType: "urn:elli:encompass:loan",
          entityId: loanId
        },
        scope: {
          entityType: "urn:elli:encompass:loan:borrower",
          entityId: appId
        },
        printMode: "LoanData",
        forms: [
          {
            type: "Custom",
            source: "Public:\\Companywide\\CMS - Allonge to Note (Post Closing) YT.doc"
          }
        ]
      },
      "Bearer " + access_token
    );

    if (!onDemand.ok) {
      throw new Error("Error ordering print document: " + onDemand.statusText);
    }

    console.log("Print Order ID:", onDemand.body.id);

    var printId = onDemand.body.id;

    // The print job takes ~15 seconds to process before the document URL is available.
    setTimeout(async () => {
      var printOrder = await http.get(
        `${apiBaseUrl}/encompassdocs/v1/documentOrders/ondemand/${printId}`,
        "Bearer " + access_token
      );

      console.log(printOrder);
      console.log(printOrder.body.documents[0].url);
      console.log(printOrder.body.documents[0].authorizationHeader);

      var output = await fetch(printOrder.body.documents[0].url, {
        method: "GET",
        headers: {
          "Authorization": printOrder.body.documents[0].authorizationHeader
        }
      });

      var blob = await output.blob();
      var printOptions = { blob };
      var app = await elli.script.getObject("application");

      await app.print(printOptions);
      await printButton.disabled(false);
    }, 15000);
  } catch (error) {
    console.error("API call failed:", error);
  }
}
