const BASE_URL = "https://concept.api.elliemae.com";

// --- Task Starter Functions ---
// Each function assigns the current user to a milestone role, updates the corresponding
// workflow task to In Progress, and saves the loan. Add new audit types here following this pattern.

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
    await taskUpdate("PC Audit - Pre-Investor (Non-Agency)", "preInvStart_Button", "auditStatus_TextBox", "Audit Started");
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

// --- Task Update ---
// Looks for an existing NOT_STARTED task matching taskName on the loan and patches it to IN_PROGRESS,
// assigning the current user. If no such task exists, creates one from the matching task template.
// Skips the entire update if the status field already has a value (task already started or completed),
// except "Instrument Validation Complete" which is treated as a restartable state.
async function taskUpdate(taskName, buttonId, statusId, statusVal) {
    const loan = await elli.script.getObject("loan");
    const http = await elli.script.getObject("http");
    const auth = await elli.script.getObject("auth");

    // Retrieve UI controls for the trigger button and status display field
    const startButton = await elli.script.getObject(buttonId);
    const statusTB = await elli.script.getObject(statusId);
    const statusValue = await statusTB.value();
    console.log("Status:", statusValue);

    // Guard: skip if the task was already started or completed
    const isRestartable = statusValue === "Instrument Validation Complete";
    const isEmpty = statusValue === "" || statusValue === undefined || statusValue === null;
    if (!isEmpty && !isRestartable) {
        alert(`${taskName} has already started or has been completed. Please review the Workflow Tasks tool for details.`);
        return;
    }

    // Disable the button immediately to prevent duplicate submissions
    await startButton.disabled(true);

    // Retrieve the current user ID and loan GUID needed for all API calls
    const authUser = await auth.getUser();
    const currentUserId = authUser.id;
    console.log("UserID:", currentUserId);

    const loanId = await loan.getField("GUID");
    console.log("Loan GUID:", loanId);

    // Obtain a short-lived access token — value is never logged for security
    const { access_token } = await auth.getAccessToken();
    if (!access_token) {
        throw new Error("Access token is undefined or empty.");
    }
    console.log("Access token granted.");

    try {
        // Fetch all workflow tasks currently on this loan
        const taskResponse = await http.get(
            `${BASE_URL}/workflow/v1/tasks?loanid=${loanId}&metadata=true`,
            `Bearer ${access_token}`
        );

        if (!taskResponse.ok) {
            throw new Error(`Error fetching task list: ${taskResponse.statusText}`);
        }

        // Find the first NOT_STARTED task that matches the target task name
        const tasks = taskResponse.body;
        const taskIndex = tasks.findIndex(t => t.name === taskName && t.status === "NOT_STARTED");
        console.log("Task index:", taskIndex);

        if (taskIndex === -1) {
            // No existing task found — look up the task template to create a new instance

            const templateResp = await http.get(
                `${BASE_URL}/workflow/v1/templates/task/items`,
                `Bearer ${access_token}`
            );

            if (!templateResp.ok) {
                throw new Error(`Error fetching task templates: ${templateResp.statusText}`);
            }

            // Locate the template whose name matches the target task
            const template = templateResp.body.find(t => t.name === taskName);
            if (!template) {
                throw new Error(`Task template not found for: "${taskName}"`);
            }

            console.log("Template ID:", template.id);
            console.log("Template Name:", template.name);

            // Create a new task from the template, set to IN_PROGRESS and assigned to the current user
            const createResp = await http.post(
                `${BASE_URL}/workflow/v1/tasks?view=entity&templateId=${template.id}`,
                {
                    "status": "IN_PROGRESS",
                    "assignee": {
                        "entityId": currentUserId,
                        "entityType": "urn:elli:encompass:user"
                    },
                    "workEntity": {
                        "entityId": loanId,
                        "entityType": "urn:elli:encompass:loan"
                    }
                },
                `Bearer ${access_token}`
            );

            if (!createResp.ok) {
                throw new Error(`Error creating task: ${createResp.statusText}`);
            }

            console.log("Task created:", template.name);
        } else {
            // Existing task found — patch its status and assignee
            const taskId = tasks[taskIndex].id;
            console.log("Task ID:", taskId);

            const patchResp = await http.patch(
                `${BASE_URL}/workflow/v1/tasks/${taskId}`,
                {
                    "status": "IN_PROGRESS",
                    "assignee": {
                        "entityId": currentUserId,
                        "entityType": "urn:elli:encompass:user"
                    }
                },
                `Bearer ${access_token}`
            );

            if (!patchResp.ok) {
                throw new Error(`Error updating task: ${patchResp.statusText}`);
            }
        }

        // Update the on-screen status field unless the prior state was "Instrument Validation Complete"
        if (!isRestartable) {
            await statusTB.value(statusVal);
        }

        alert(`${taskName} has been updated to In Progress and assigned to you. Please proceed to the Workflow Tasks tool to begin your audit.`);

    } catch (error) {
        console.error("API call failed:", error);
        alert("Failed to make updates to the audit details. Contact an administrator for assistance.");
        // Re-enable the button so the user can retry
        await startButton.disabled(false);
    }
}

// --- Assign User to Milestone Role ---
// Fetches the list of milestone-free roles on the loan, finds the entry matching roleName,
// and patches it to assign the current user — updating the File Contacts on the loan.
async function assignUserToMilestoneRole(roleName, buttonId) {
    const loan = await elli.script.getObject("loan");
    const http = await elli.script.getObject("http");
    const auth = await elli.script.getObject("auth");

    // Disable the button immediately to prevent duplicate submissions
    const startButton = await elli.script.getObject(buttonId);
    await startButton.disabled(true);

    // Retrieve the current user ID and loan GUID needed for all API calls
    const authUser = await auth.getUser();
    const currentUserId = authUser.id;
    console.log("UserID:", currentUserId);

    const loanId = await loan.getField("GUID");
    console.log("Loan GUID:", loanId);

    // Obtain a short-lived access token — value is never logged for security
    const { access_token } = await auth.getAccessToken();
    if (!access_token) {
        throw new Error("Access token is undefined or empty.");
    }
    console.log("Access token granted.");

    try {
        // Fetch all milestone-free (contact) roles assigned to this loan
        const rolesResponse = await http.get(
            `${BASE_URL}/encompass/v3/loans/${loanId}/milestoneFreeRoles`,
            `Bearer ${access_token}`
        );

        if (!rolesResponse.ok) {
            throw new Error(`Error fetching milestone free roles: ${rolesResponse.statusText}`);
        }

        // Locate the role entry whose entityName matches the target role
        const roles = rolesResponse.body;
        const role = roles.find(r => r.loanAssociate.role.entityName === roleName);
        if (!role) {
            throw new Error(`Milestone role not found: "${roleName}"`);
        }

        console.log("Role ID:", role.id);
        console.log("Role:", role.loanAssociate.role.entityName);

        // Patch the role entry to assign the current user as the loan associate
        const patchResp = await http.patch(
            `${BASE_URL}/encompass/v3/loans/${loanId}/milestoneFreeRoles`,
            [
                {
                    "id": role.id,
                    "loanAssociate": {
                        "loanAssociateType": "User",
                        "user": {
                            "entityId": currentUserId,
                            "entityType": "User"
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

// --- Loan Save ---
// Commits all pending field changes to the loan record in Encompass
async function loanSave() {
    const loan = await elli.script.getObject("loan");
    await loan.commit();
}
