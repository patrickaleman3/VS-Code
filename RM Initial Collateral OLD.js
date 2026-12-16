var currentUser = fullNameCalc();

async function form_load() {
    statusBoxDisable("icStart_Button", "icStatus_TextBox");

    var ln = await elli.script.getObject("loan");
    await ln.setFields({
        "CX.PCC.CONDS.TRIGGER": "NOW",
        "CX.RM.CONDS.EMAILREQTRIG": "SET"
    });
}

function closingDocsData_Button_click() {
    openModal('Closing Document Data');
}

function pkgRecvd_change() {
    setByUser("pkgRecvd_TextBox", "pkgRecvd_Calendar");
}

function pkgScan_change() {
    setByUser("pkgScan_TextBox", "pkgScan_Calendar");
}

function appvdDelivery_change() {
    setByUser("appvdDelivery_TextBox", "appvdDelivery_Calendar");
}

function shipCust_change() {
    setByUser("shipCust_TextBox", "shipCust_Calendar");
}

function rmOrdered_change() {
    setByUser("rmOrdered_TextBox", "rmOrdered_Calendar");
}

function allongeToNote_Button_click() {
    openModal('Allonge to Note');
}

async function setByUser(recBy, recOn) {
    var [pprRcvdBy, pprRcvdDt] = await Promise.all([
        elli.script.getObject(recBy),
        elli.script.getObject(recOn)
    ]);

    var valDt = await pprRcvdDt.value();
    if (valDt === "") {
        pprRcvdBy.value("");
    } else {
        pprRcvdBy.value(currentUser);
    }
}

async function fullNameCalc() {
    var user = await elli.script.getObject('auth');
    var userObj = await user.getUser();
    var fullName = await userObj.firstName.concat(" ", userObj.lastName);

    var result = await fullName;

    return result;
}

async function statusBoxDisable(buttonId, statusId) {
    var auditStatusButton = await elli.script.getObject(buttonId);
    var auditStatusTB = await elli.script.getObject(statusId);
    var tbValue = await auditStatusTB.value();

    console.log("Status: ", tbValue);

    if (tbValue !== "" && tbValue !== undefined && tbValue !== null) {
        auditStatusButton.disabled(true);
    }
}

async function openModal(modalName) {
    var app = await elli.script.getObject("application");

    var modalOptions = {
        'type': 'form',
        'size': 'lg',
        'name': modalName,
        'showFooter': true,
        'formType': 'CUSTOM_FORM'
    };

    var navResp = await app.openModal(modalOptions);
}

async function emailCondsReq() {
    var ln = await elli.script.getObject("loan");
    var [funder, lnNum, bfName, blName, sAgent, sAgentEmail] = await Promise.all([
        ln.getField("1857"),
        ln.getField("364"),
        ln.getField("4000"),
        ln.getField("4002"),
        ln.getField("610"),
        ln.getField("87")
    ]);

    var sCompanyEmail;

    if (sAgent.toLowerCase().includes("vylla")) {
        sCompanyEmail = "postclose@vylla.com";
    } else if (sAgent.toLowerCase().includes("cusa") || sAgent.toLowerCase().includes("closing u")) {
        sCompanyEmail = "qcdept@closingusa.com";
    } else {
        sCompanyEmail = sAgentEmail;
    }

    var borr = await blName.concat(", ", bfName);
    var addrs = await funder.concat(", ", sCompanyEmail);
    var emailCC = "SecondaryCollateral@carringtonms.com";
    var subj = "Post-Close Conditions Request for: TESTER Loan #".concat(lnNum, "; ", borr);
    var body = await ln.getField("CX.RM.CONDS.EMAILREQBODY");

    window.open("mailto:" + addrs + "?cc=" + encodeURIComponent(emailCC) + "&subject=" + encodeURIComponent(subj) + "&body=" + encodeURIComponent(body));
}