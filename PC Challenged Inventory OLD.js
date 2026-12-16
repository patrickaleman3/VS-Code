async function form_load(ctrl) {
    var ciCB = await elli.script.getObject("ci_Checkbox");
    var ciGB = await elli.script.getObject("ci_GroupBox");
    var pciCB = await elli.script.getObject("pci_Checkbox");
    var pciGB = await elli.script.getObject("pci_GroupBox");
    var ciVal = await ciCB.value();
    var pciVal = await pciCB.value();

    if (!ciVal && !pciVal) {
        //do nothing
    } else if (ciVal) {
        pciGB.disabled(true);
    } else if (pciVal) {
        ciGB.disabled(true);
    }

    var preDemandSentCal = await elli.script.getObject("preDemandSent_Calendar");
    var preDemandTB = await elli.script.getObject("preDemandDays_TextBox");
    var calValue = await preDemandSentCal.value();

    if (calValue) {
        await preDemandTB.disabled(false);
    }

    await tbLoadColor();
}

async function ci_change(ctrl) {
    var ciCB = await elli.script.getObject("ci_Checkbox");
    var ciCal = await elli.script.getObject("ci_Calendar");
    var ciTB = await elli.script.getObject("ci_TextBox");
    var pciGB = await elli.script.getObject("pci_GroupBox");
    var ciVal = await ciCB.value();

    if (ciVal) {
        pciGB.disabled(true);
        ciCal.value(formatDate(Date()));
        ciTB.value(fullNameCalc());
    } else {
        pciGB.disabled(false);
    }
}

async function pci_change(ctrl) {
    var pciCB = await elli.script.getObject("pci_Checkbox");
    var pciCal = await elli.script.getObject("pci_Calendar");
    var pciTB = await elli.script.getObject("pci_TextBox");
    var ciGB = await elli.script.getObject("ci_GroupBox");
    var pciVal = await pciCB.value();

    if (pciVal) {
        ciGB.disabled(true);
        pciCal.value(formatDate(Date()));
        pciTB.value(fullNameCalc());
    } else {
        ciGB.disabled(false);
    }
}

async function sp_change(ctrl) {
    var spCB = await elli.script.getObject("sp_Checkbox");
    var spCal = await elli.script.getObject("sp_Calendar");
    var spTB = await elli.script.getObject("sp_TextBox");
    var spVal = await spCB.value();

    if (spVal) {
        spCal.value(formatDate(Date()));
        spTB.value(fullNameCalc());
    }
}

async function suspense_Button_click(ctrl) {
    var ln = await elli.script.getObject("loan");

    await ln.setFields({
        "CX.PC.SUSPHIST.TRIGGER": "ADD"
    });
}

async function suspenseHistoryShow_Button_click(ctrl) {
    var suspenseMulti = await elli.script.getObject("defectHistory_Multi");
    Toggle_Visible(suspenseMulti);
}

async function repurchaseHistoryShow_Button_click(ctrl) {
    var repurchaseMulti = await elli.script.getObject("repurchaseHistory_Multi");
    Toggle_Visible(repurchaseMulti);
}

async function referredHistoryShow_Button_click(ctrl) {
    var referredMulti = await elli.script.getObject("referredHistory_Multi");
    Toggle_Visible(referredMulti);    
}

async function corrRep_Button_click(ctrl) {
    var ln = await elli.script.getObject("loan");

    await ln.setFields({
        "CX.PC.CORRHIST.TRIGGER": "ADD"
    });
}

async function legalRef_Button_click(ctrl) {
    var ln = await elli.script.getObject("loan");

    await ln.setFields({
        "CX.PC.LEGREFHIST.TRIGGER": "ADD"
    });
}

async function sdDDSubd_change(ctrl) {
    updatedBy("sdDDSubd_Calendar", "sdDDSubdBy_TextBox");
}

async function defectUpdated_change(ctrl) {
    updatedBy("defectUpdated_Calendar", "defectUpdated_TextBox");
}

async function craComplete_change(ctrl) {
    updatedBy("craComplete_Calendar", "craComplete_TextBox");
}

function craUWComplete_change(ctrl) {
    updatedBy("craUWComplete_Calendar", "craUWComplete_TextBox");
}

async function bidPrice_change(ctrl) {
    var bidTB = await elli.script.getObject("bidPrice_TextBox");
    var bidValue = await bidTB.value();
    var sdLossTB = await elli.script.getObject("sdLoss_TextBox");
    var loanAmtTB = await elli.script.getObject("loanAmt_TextBox");
    var lnAmt = await loanAmtTB.value();
    var calc = ((100 - bidValue) / 100 * lnAmt);

    await sdLossTB.value(calc);

    if (calc > 0) {
        await sdLossTB.color("#FFC9C9");
    } else if (calc < 0) {
        await sdLossTB.color("#B9F8CF");
    } else {
        await sdLossTB.color("#EBEDF0");
    }
}

async function srCost_change(ctrl) {
    await srLoss_calc();
}

async function gain_change(ctrl) {
    await srLoss_calc();
}

async function preDemandSent_change(ctrl) {
    var preDemandSentCal = await elli.script.getObject("preDemandSent_Calendar");
    var preDemandDueCal = await elli.script.getObject("preDemandDue_Calendar");
    var preDemandTB = await elli.script.getObject("preDemandDays_TextBox");
    var calValue = await preDemandSentCal.value();

    if (calValue != "") {
        await preDemandTB.disabled(false);
    } else {
        await preDemandDueCal.value("");
        await preDemandTB.value("");
        await preDemandTB.disabled(true);
    }
}

async function updatedBy(calendar, textbox) {
    var calObj = await elli.script.getObject(calendar);
    var tbObj = await elli.script.getObject(textbox);
    var calVal = await calObj.value();

    if (calVal != "") {
        await tbObj.value(fullNameCalc());
    } else {
        await tbObj.value("");
    }
}

async function tbLoadColor(ctrl) {
    var sdLossTB = await elli.script.getObject("sdLoss_TextBox");
    var srLossTB = await elli.script.getObject("srLoss_TextBox");
    var sdVal = await sdLossTB.value();
    var srVal = await srLossTB.value();

    if (sdVal > 0) {
        await sdLossTB.color("#FFC9C9");
    } else if (sdVal < 0) {
        await sdLossTB.color("#B9F8CF");
    } else {
        //do nothing
    }

    if (srVal > 0) {
        await srLossTB.color("#FFC9C9");
    } else if (srVal < 0) {
        await srLossTB.color("#B9F8CF");
    } else {
        //do nothing
    }
}

async function srLoss_calc(ctrl) {
    var srTB = await elli.script.getObject("srCost_TextBox");
    var gainTB = await elli.script.getObject("gain_TextBox");
    var srValue = await srTB.value();
    var gainValue = await gainTB.value();
    var srLossTB = await elli.script.getObject("srLoss_TextBox");
    var loanAmtTB = await elli.script.getObject("loanAmt_TextBox");
    var lnAmt = await loanAmtTB.value();

    var calc = ((100 - srValue) + (100 - gainValue)) / 100 * lnAmt;

    if (gainValue === 0.000) {
        alert("Gain on Sale must be greater than 0.");
        await gainTB.value("");
        await srLossTB.color("#EBEDF0");
    } else if (gainValue === "") {
        await srLossTB.value("");
        await srLossTB.color("#EBEDF0");
    } else if (calc > 0) {
        await srLossTB.value(calc);
        await srLossTB.color("#FFC9C9");
    } else if (calc < 0) {
        await srLossTB.value(calc);
        await srLossTB.color("#B9F8CF");
    } else {
        await srLossTB.value(calc);
        await srLossTB.disabled(true);
        await srLossTB.color("#EBEDF0");
    }
}

async function fullNameCalc() {
    var user = await elli.script.getObject('auth');
    var userObj = await user.getUser();
    var fullName = await userObj.firstName.concat(" ", userObj.lastName);

    var result = fullName;

    return result;
}

function formatDate(inputDate) {
    var dateObj = new Date(inputDate);
    return dateObj.toISOString().slice(0, 10);
}

async function Toggle_Visible(handle) {
    var visible = await handle.visible();
    handle.visible(!visible);
}