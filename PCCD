async function form_load(ctrl) {
    await reasonOptions("type1_Dropdown", "reason1_Dropdown", "amount1_TextBox", "Yes");
    await reasonOptions("type2_Dropdown", "reason2_Dropdown", "amount2_TextBox", "Yes");
    await reasonOptions("type3_Dropdown", "reason3_Dropdown", "amount3_TextBox", "Yes");
    await reasonOptions("type4_Dropdown", "reason4_Dropdown", "amount4_TextBox", "Yes");
    
    await statusBoxDisable("tridStart_Button","tridStatus_TextBox");
}

function type1_Dropdown_change(ctrl) {
    reasonOptions("type1_Dropdown", "reason1_Dropdown", "amount1_TextBox", "No");
    sectCostCenter("type1_Dropdown","cc1_TextBox");
}

function type2_Dropdown_change(ctrl) {
    reasonOptions("type2_Dropdown", "reason2_Dropdown", "amount2_TextBox", "No");
    sectCostCenter("type2_Dropdown","cc2_TextBox");
}

function type3_Dropdown_change(ctrl) {
    reasonOptions("type3_Dropdown", "reason3_Dropdown", "amount3_TextBox", "No");
    sectCostCenter("type3_Dropdown","cc3_TextBox");
}

function type4_Dropdown_change(ctrl) {
    reasonOptions("type4_Dropdown", "reason4_Dropdown", "amount4_TextBox", "No");
    sectCostCenter("type4_Dropdown","cc4_TextBox");
}

async function reasonOptions(ddId, reasonId, amtID, formLoad) {
    var ddType = await elli.script.getObject(ddId);
    var ddReason = await elli.script.getObject(reasonId);
    var amtTB = await elli.script.getObject(amtID);
    var ddValue = await ddType.value();
    var fLoad = await formLoad;

    if (fLoad === "No") {
        await ddReason.value("");
    }

    const prList = [
        { key: "", value: "" },
        { key: "Cashout Not Allowed", value: "Cashout Not Allowed" },
        { key: "Excess Lender Credit", value: "Excess Lender Credit" },
        { key: "Loan Amount Miscalculated", value: "Loan Amount Miscalculated" },
        { key: "Not Reflected in FiServ", value: "Not Reflected in FiServ" },
        { key: "Tolerance Cure", value: "Tolerance Cure" },
        { key: "LVA Funding Fee Refund", value: "VA Funding Fee Refund" },
        { key: "VA Unallowable Fee Refund", value: "VA Unallowable Fee Refund" },
        { key: "Recording Fee Refund", value: "Recording Fee Refund" },
        { key: "SC Attorney Fee", value: "SC Attorney Fee" },
        { key: "VA IRRRL Recoupment", value: "VA IRRRL Recoupment" }
    ];

    const cureList = [
        { key: "", value: "" },
        { key: "MI Error", value: "MI Error" },
        { key: "Repairs", value: "Repairs" },
        { key: "NTB", value: "NTB" },
        { key: "Regulatory", value: "Regulatory" }
    ];

    let prOptions = await prList.map(x => {
        let entry = { value: x, key: x };
        return entry;
    });

    let cureOptions = await cureList.map(y => {
        let entry2 = { value: y, key: y };
        return entry2;
    });

    if (ddValue === "") {
        await ddReason.value("");
        await amtTB.value("");
        await ddReason.disabled(true);
        await amtTB.disabled(true);
    } else if (ddValue === "Principal Reduction") {
        await ddReason.options(prList);
        await ddReason.disabled(false);
        await amtTB.disabled(false);
    } else if (ddValue === "Cure") {
        await ddReason.options(cureList);
        await ddReason.disabled(false);
        await amtTB.disabled(false);
    }
}

function amount1_TextBox_change(ctrl) {
    totalAmountCalc();
}

function amount2_TextBox_change(ctrl) {
    totalAmountCalc();
}

function amount3_TextBox_change(ctrl) {
    totalAmountCalc();
}

function amount4_TextBox_change(ctrl) {
    totalAmountCalc();
}

async function totalAmountCalc() {
    var amt1 = await elli.script.getObject("amount1_TextBox");
    var amt2 = await elli.script.getObject("amount2_TextBox");
    var amt3 = await elli.script.getObject("amount3_TextBox");
    var amt4 = await elli.script.getObject("amount4_TextBox");
    var totalAmt = await elli.script.getObject("totalAmount_TextBox");

    var amt1Value = await amt1.value();
    var amt2Value = await amt2.value();
    var amt3Value = await amt3.value();
    var amt4Value = await amt4.value();

    if (amt1Value === null || amt1Value === undefined || amt1Value === "") {
        amt1Value = 0;
    }
    if (amt2Value === null || amt2Value === undefined || amt2Value === "") {
        amt2Value = 0;
    }
    if (amt3Value === null || amt3Value === undefined || amt3Value === "") {
        amt3Value = 0;
    }
    if (amt4Value === null || amt4Value === undefined || amt4Value === "") {
        amt4Value = 0;
    }

    var calcTotal = amt1Value + amt2Value + amt3Value + amt4Value;

    await totalAmt.value(calcTotal);
}

async function sectCostCenter(typeId, ccId) {
    var typeDD = await elli.script.getObject(typeId);
    var typeValue = await typeDD.value();
    var ccTB = await elli.script.getObject(ccId);
    var pCenter = await elli.script.getObject("prodCenter_TextBox");
    var pCenterValue = await pCenter.value();

    if (typeValue !== "") {
        if (pCenterValue === "Correspondent - CA" || pCenterValue === "Correspondent - CT") {
            await ccTB.value("63010");
        } else if (pCenterValue === "Retail - CA") {
            await ccTB.value("62330");
        } else if (pCenterValue === "Retail - FL") {
            await ccTB.value("62340");
        } else if (pCenterValue === "Wholesale - East 1" || pCenterValue === "CWholesale - East 2") {
            await ccTB.value("62410");
        } else if (pCenterValue === "Wholesale - Non-Agency") {
            await ccTB.value("62460");
        } else if (pCenterValue === "Wholesale - West 1") {
            await ccTB.value("62400");
        }
    } else {
        await ccTB.value("");
    }
}

async function statusBoxDisable(buttonId,statusId) {
    var auditStatusButton = await elli.script.getObject(buttonId);
    var auditStatusTB = await elli.script.getObject(statusId);
    var tbValue = await auditStatusTB.value();

    console.log("Status: ", tbValue);

    if (tbValue !== "" && tbValue !== undefined && tbValue !== null) {
        await auditStatusButton.disabled(true);
    }
}