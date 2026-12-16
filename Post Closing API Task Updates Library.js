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

// Centralize the common Encompass objects used by the workflow helpers.
async function getLoanContext() {
    const loan = await elli.script.getObject("loan");
    const http = await elli.script.getObject("http");
    const auth = await elli.script.getObject("auth");

    return { loan, http, auth };
}

async function startRMInitialTask() {
    await assignUserToMilestoneRole("Collateral Auditor", "icStart_Button");
    await taskUpdate("RM Audit - Initial Collateral", "icStart_Button", "icStatus_TextBox", "Pending");
    await loanSave();
}

async function startTRIDTask() {
    await assignUserToMilestoneRole("TRID Auditor", "tridStart_Button");
    await taskUpdate("PC Audit - TRID", "tridStart_Button", "tridStatus_TextBox", "In Progress");
    await loanSave();
}

async function startPreInvAudit() {
    await assignUserToMilestoneRole("Pre-Investor Auditor", "preInvStart_Button");
    await auditTypePreInv();
    await loanSave();
}

async function startRecFeeAudit() {
    await assignUserToMilestoneRole("Rec Fee Auditor", "recFeeStart_Button");
    await taskUpdate("PC Audit - Recording Fee Audit", "recFeeStart_Button", "recFeeStatus_TextBox", "Audit Started");
    await loanSave();
}

async function startFinalAudit() {
    await assignUserToMilestoneRole("Trailing Doc Auditor", "fcStart_Button");
    await taskUpdate("RM Audit - Final Collateral (DOT)", "fcStart_Button", "fcStatus_TextBox", "In Progress");
    await loanSave();
}

async function startAOMAudit() {
    await assignUserToMilestoneRole("Trailing Doc Auditor", "aomStart_Button");
    await taskUpdate("RM Audit - Final Collateral (AOM) - Maine", "aomStart_Button", "aomStatus_TextBox", "In Progress");
    await loanSave();
}

async function startFTPAudit() {
    await assignUserToMilestoneRole("Trailing Doc Auditor", "ftpStart_Button");
    await taskUpdate("RM Audit - Final Collateral (FTP)", "ftpStart_Button", "ftpStatus_TextBox", "In Progress");
    await loanSave();
}

async function startFHAAudit() {
    await assignUserToMilestoneRole("Insuring Auditor", "fhaStart_Button");
    await taskUpdate("PC Audit - FHA", "fhaStart_Button", "fhaStatus_TextBox", "In Progress");
    await loanSave();
}

async function startVAudit() {
    await assignUserToMilestoneRole("Insuring Auditor", "vaStart_Button");
    await taskUpdate("PC Audit - VA", "vaStart_Button", "vaStatus_TextBox", "In Progress");
    await loanSave();
}

async function startUSDAAudit() {
    await assignUserToMilestoneRole("Insuring Auditor", "usdaStart_Button");
    await taskUpdate("PC Audit - USDA", "usdaStart_Button", "usdaStatus_TextBox", "In Progress");
    await loanSave();
}

// Main workflow helper used by each audit button to create or update a task.
async function taskUpdate(taskName, buttonId, statusId, statusVal) {
    const { loan, http, auth } = await getLoanContext();

    var startButton = await elli.script.getObject(buttonId);
    var statusTB = await elli.script.getObject(statusId);
    var statusValue = await statusTB.value();
    console.log("Status:", statusValue);

    var authUser = await auth.getUser();
    var currentUserId = "";

    if (authUser && authUser.id) {
        currentUserId = authUser.id;
    }

    console.log("UserID:", currentUserId);

    var loanId = await loan.getField("GUID");
    console.log("Loan GUID:", loanId);

    var apiBaseUrl = await getApiBaseUrl();

    // Only continue if the status is blank or indicates the recording fee audit has already been validated.
    if (!(statusValue === "" || statusValue === undefined || statusValue === null || statusValue === "Instrument Validation Complete")) {
        alert("This audit has already started or has been completed. Please review the Workflow Tasks tool for details.");
        return;
    }

    await startButton.disabled(true);

    var { access_token } = await auth.getAccessToken();

    if (!access_token) {
        throw new Error("Access token is undefined or empty.");
    }

    console.log("Access token granted.");

    try {
        var taskResponse = await http.get(
            `${apiBaseUrl}/workflow/v1/tasks?loanid=${loanId}&metadata=true`,
            `Bearer ${access_token}`
        );

        if (!taskResponse.ok) {
            throw new Error(`Error fetching API details: ${taskResponse.statusText}`);
        }

        console.log("Fetch Details:", taskResponse);

        // Look for an existing NOT_STARTED task with the same name before creating a new one.
        var myArray = [];

        if (taskResponse.body && Array.isArray(taskResponse.body)) {
            myArray = taskResponse.body;
        }

        var target = -1;

        for (var i = 0; i < myArray.length; i++) {
            if (myArray[i].name === taskName && myArray[i].status === "NOT_STARTED") {
                target = i;
                break;
            }
        }

        console.log("Target:", target);

        if (target === -1) {
            // If no matching task exists, find the task template and create the task.
            var templateResp = await http.get(
                `${apiBaseUrl}/workflow/v1/templates/task/items`,
                `Bearer ${access_token}`
            );

            if (!templateResp.ok) {
                throw new Error(`Error finding template id: ${templateResp.statusText}`);
            }

            console.log("Task Template Details:", templateResp);

            var myArray2 = [];

            if (templateResp.body && Array.isArray(templateResp.body)) {
                myArray2 = templateResp.body;
            }

            var targetTemplate = null;

            for (var i = 0; i < myArray2.length; i++) {
                if (myArray2[i].name === taskName) {
                    targetTemplate = myArray2[i];
                    break;
                }
            }

            if (!targetTemplate) {
                throw new Error(`No task template found for "${taskName}"`);
            }

            var templateId = targetTemplate.id;
            var templateName = targetTemplate.name;
            console.log("Template ID:", templateId);
            console.log("Task Name:", templateName);

            var postResp = await http.post(
                `${apiBaseUrl}/workflow/v1/tasks?view=entity&templateId=${templateId}`,
                {
                    status: "IN_PROGRESS",
                    assignee: {
                        entityId: currentUserId,
                        entityType: "urn:elli:encompass:user"
                    },
                    workEntity: {
                        entityId: loanId,
                        entityType: "urn:elli:encompass:loan"
                    }
                },
                `Bearer ${access_token}`
            );

            if (!postResp.ok) {
                throw new Error(`Error adding task: ${postResp.statusText}`);
            }

            console.log("Post Response:", postResp);
            console.log("Task created:", templateName);
        } else {
            var taskId = myArray[target].id;
            console.log("Task ID:", taskId);

            var patchResp = await http.patch(
                `${apiBaseUrl}/workflow/v1/tasks/${taskId}`,
                {
                    status: "IN_PROGRESS",
                    assignee: {
                        entityId: currentUserId,
                        entityType: "urn:elli:encompass:user"
                    }
                },
                `Bearer ${access_token}`
            );

            if (!patchResp.ok) {
                throw new Error(`Error updating task details: ${patchResp.statusText}`);
            }
        }

        alert(`The ${taskName} has been updated to In Progress and assigned to you. Please proceed to the Workflow Tasks tool to begin your audit.`);

        if (statusValue !== "Instrument Validation Complete") {
            await statusTB.value(statusVal);
        }
    } catch (error) {
        console.error("API call failed:", error);
        alert("Failed to make updates to the audit details. Contact an administrator for assistance.");
        await startButton.disabled(false);
    }
}

// Assign the current user to the milestone free role used by the audit flow.
async function assignUserToMilestoneRole(roleName, buttonId) {
    const { loan, http, auth } = await getLoanContext();

    var startButton = await elli.script.getObject(buttonId);
    await startButton.disabled(true);

    var { access_token } = await auth.getAccessToken();

    if (!access_token) {
        throw new Error("Access token is undefined or empty.");
    }

    console.log("Access token granted.");

    var loanId = await loan.getField("GUID");
    console.log("Loan GUID:", loanId);

    var apiBaseUrl = await getApiBaseUrl();

    try {
        var userResponse = await http.get(
            `${apiBaseUrl}/encompass/v3/loans/${loanId}/milestoneFreeRoles`,
            `Bearer ${access_token}`
        );

        if (!userResponse.ok) {
            throw new Error(`Error fetching user details: ${userResponse.statusText}`);
        }

        console.log("Fetch Details:", userResponse);

        var authUser = await auth.getUser();
        var currentUserId = "";

        if (authUser && authUser.id) {
            currentUserId = authUser.id;
        }

        console.log("UserID:", currentUserId);

        // Find the milestone role entry that matches the requested role name.
        var myArray = [];

        if (userResponse.body && Array.isArray(userResponse.body)) {
            myArray = userResponse.body;
        }

        var target = -1;

        for (var i = 0; i < myArray.length; i++) {
            if (myArray[i].loanAssociate && myArray[i].loanAssociate.role && myArray[i].loanAssociate.role.entityName === roleName) {
                target = i;
                break;
            }
        }

        console.log("Target:", target);

        if (target === -1) {
            throw new Error(`Role "${roleName}" was not found in milestone free roles.`);
        }

        var milestoneFreeRoleId = myArray[target].id;
        var msFreeRoleName = "";

        if (myArray[target].loanAssociate && myArray[target].loanAssociate.role && myArray[target].loanAssociate.role.entityName) {
            msFreeRoleName = myArray[target].loanAssociate.role.entityName;
        }
        console.log("Role ID:", milestoneFreeRoleId);
        console.log("Role:", msFreeRoleName);

        var patchResp = await http.patch(
            `${apiBaseUrl}/encompass/v3/loans/${loanId}/milestoneFreeRoles`,
            [
                {
                    id: milestoneFreeRoleId,
                    loanAssociate: {
                        loanAssociateType: "User",
                        user: {
                            entityId: currentUserId,
                            entityType: "User"
                        }
                    }
                }
            ],
            `Bearer ${access_token}`
        );

        if (!patchResp.ok) {
            throw new Error(`Error updating milestone free role: ${patchResp.statusText}`);
        }

        alert(`The ${roleName} has been successfully updated in the File Contacts.`);
    } catch (error) {
        console.error("API call failed:", error);
        alert(`Failed to update ${roleName} in File Contacts. Contact an administrator for assistance.`);
    }
}

// Determine which pre-investor audit task should be used based on loan type and lien position.
async function auditTypePreInv() {
    const loan = await elli.script.getObject("loan");
    var loanType = await loan.getField("1172");
    var product = (await loan.getField("1401")) || "";
    var lienPosition = await loan.getField("420");

    var auditType = "";

    if (loanType === "Conventional" && product.charAt(0) !== "N" && lienPosition === "FirstLien") {
        auditType = "PC Audit - Pre-Investor (Agency)";
    } else if (lienPosition === "SecondLien") {
        auditType = "PC Audit - Closed-End Seconds";
    } else if (product.charAt(0) === "N") {
        auditType = "PC Audit - Pre-Investor (Non-Agency)";
    }

    if (!auditType) {
        alert("No matching pre-investor audit type was found for this loan.");
        return;
    }

    await taskUpdate(auditType, "preInvStart_Button", "auditStatus_TextBox", "Audit Started");
}

// Save the loan after updating workflow and role information.
async function loanSave() {
    const loan = await elli.script.getObject("loan");
    await loan.commit();
}
