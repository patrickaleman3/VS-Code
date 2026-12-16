var currentUser = fullNameCalc();

async function noFees_change(ctrl) {
    var noFeeCB = await elli.script.getObject("noFees_CheckBox");
    var val1 = await noFeeCB.value();
    var recFeeTB = await elli.script.getObject("recFee_TextBox");
    var val2 = await recFeeTB.value();

    if (val2 > 0 && val1) {
        if (confirm("This will clear the Fee Verified on Instrument value input.  Click OK to proceed or cancel.")) {
            await recFeeTB.value(0);
        } else {
            await noFeeCB.value("");
        }
    }

    if (val1) {
        await recFeeTB.disabled(true);
    } else {
        recFeeTB.disabled(false);
    }

    calcRefundDue();
}

async function recFeeVerified_change(ctrl) {
    var noFeeCB = await elli.script.getObject("noFees_CheckBox");
    var val1 = await noFeeCB.value();
    var recFeeTB = await elli.script.getObject("recFee_TextBox");
    var val2 = await recFeeTB.value();

    if (val2 > 0 && val1) {
        await noFeeCB.value("");
    }

    calcRefundDue();
}

async function otherRecFee_change(ctrl) {
    calcRefundDue();
}

function titleEscrow_change(ctrl) {
    calcRefundDue();
}

async function calcRefundDue() {
    var recFeeCharged = await elli.script.getObject("recFeeCharged_TextBox");
    var valFee = await recFeeCharged.value();
    var recFee = await elli.script.getObject("recFee_TextBox");
    var val1Fee = await recFee.value();
    var otherRecFee = await elli.script.getObject("otherRecFee_TextBox");
    var val2Fee = await otherRecFee.value();
    var titleEscrowFee = await elli.script.getObject("titleEscrow_TextBox");
    var val3Fee = await titleEscrowFee.value();

    if (valFee === "" || valFee === null || valFee === undefined) {
        valFee = 0;
    }

    if (val1Fee === "" || val1Fee === null || val1Fee === undefined) {
        val1Fee = 0;
    }

    if (val2Fee === "" || val2Fee === null || val2Fee === undefined) {
        val2Fee = 0;
    }

    if (val3Fee === "" || val3Fee === null || val3Fee === undefined) {
        val3Fee = 0;
    }

    var refDue = await valFee - (val1Fee + val2Fee + val3Fee);

    var refundDue = await elli.script.getObject("refundDue_TextBox");

    if (refDue > 0) {
        await refundDue.value(refDue);
    } else {
        await refundDue.value("0");
    }
}

async function sendEmail_Button_click(ctrl) {
    var ln = await elli.script.getObject("loan");
    var [lnNum, eAddr, street, city, state, zip, titleNo, refund] = await Promise.all([
        ln.getField("364"),
        ln.getField("88"),
        ln.getField("11"),
        ln.getField("12"),
        ln.getField("14"),
        ln.getField("15"),
        ln.getField("187"),
        ln.getField("CX.RECORDINGFEEREFUNDDUE")
    ]);

    var USDollar = new Intl.NumberFormat('en-US', {
        style: 'currency',
        currency: 'USD',
    });

    var refundFormatted = USDollar.format(refund);
    var subj = "Loan #: ".concat(lnNum, "; Settlement Agent File Number: ", titleNo, "; Property Address: ", street, ", ", city, ", ", state, " ", zip);
    var line1 = "The amount charged for the Recorded Security Instrument at Settlement exceeds the amount charged by the County Recorder, in the amount of ".concat(refundFormatted, ".");
    var line2 = "Please provide evidence of refund to RecordingFeeRefund@carringtonms.com.";
    var body = line1.concat("\n", line2);

    if (!eAddr) {
        window.alert("There is no email address input for the Title Company. Add that before proceeding.");
    } else {
        window.open("mailto:" + eAddr + "?subject=" + encodeURIComponent(subj) + "&body=" + encodeURIComponent(body));
    }
}

function refundReq_change(ctrl) {
    setByUser("refundReqBy_TextBox", "refundReq_Calendar");
}

function prOrCheckDt_change(ctrl) {
    setByUser("refundReqSentBy_TextBox", "prOrCheckDt_Calendar");
}

function endAudit_Calendar_change(ctrl) { 
    setByUser("endAuditBy_TextBox","endAudit_Calendar");
}

async function setByUser(recBy, recOn) {
    var [pprRcvdBy, pprRcvdDt] = await Promise.all([
        elli.script.getObject(recBy),
        elli.script.getObject(recOn)
    ]);

    var valDt = await pprRcvdDt.value();
    if (valDt === "") {
        await pprRcvdBy.value("");
    } else {
        await pprRcvdBy.value(currentUser);
    }
}

async function fullNameCalc() {
    var user = await elli.script.getObject('auth');
    var userObj = await user.getUser();
    var fullName = await userObj.firstName.concat(" ", userObj.lastName);

    var result = fullName;

    return result;
}

async function Toggle_Enable(handle) {
    var enable = await handle.enabled();
    handle.enabled(!enable);
}

async function form_load(ctrl) {
    var noFeeCB = await elli.script.getObject("noFees_CheckBox");
    var val1 = await noFeeCB.value();
    var recFeeTB = await elli.script.getObject("recFee_TextBox");

    if (val1) {
        recFeeTB.disabled(true);
    }

    var startBy = await elli.script.getObject("startAuditBy_TextBox");
    var startByVal = await startBy.value();
    var endBy = await elli.script.getObject("endAuditBy_TextBox");
    var endByVal = await endBy.value();

    if (startByVal === "<Automation> User") {
        startBy.value(currentUser);
    }

    if (endByVal === "<Automation> User") {
        endBy.value(currentUser);
    }

    await statusBoxDisable("recFeeStart_Button","recFeeStatus_TextBox","startAudit_Calendar");
}

async function statusBoxDisable(buttonId,statusId,auditDateId) {
    var auditStatusButton = await elli.script.getObject(buttonId);
    var auditStatusTB = await elli.script.getObject(statusId);
    var tbValue = await auditStatusTB.value();

    console.log("Status: ", tbValue);

    if ((tbValue !== "" && tbValue !== undefined && tbValue !== null) && tbValue !== "Instrument Validation Complete") {
        await auditStatusButton.disabled(true);
    }
}