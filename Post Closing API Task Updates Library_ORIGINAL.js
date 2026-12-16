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

async function taskUpdate(taskName, buttonId, statusId, statusVal) {
    const loan = await elli.script.getObject("loan");
    const http = await elli.script.getObject("http");
    const auth = await elli.script.getObject("auth");

    //Get the button & status control ID
    var startButton = await elli.script.getObject(buttonId);
    var statusTB = await elli.script.getObject(statusId);
    var statusValue = await statusTB.value();
    console.log("Status: ", statusValue);

    //Get current user in loan file
    const authUser = await auth.getUser();
    const currentUserId = await authUser.id;
    console.log("UserID:", currentUserId);

    // Get the current loan ID
    const loanId = await loan.getField("GUID");
    console.log("Loan GUID:", loanId);

    //perform task updates ONLY if status is blank or Instrument Validation Complete (PC Recording Fee Audit)
    if (statusValue === "" || statusValue === undefined || statusValue === null || statusValue === "Instrument Validation Complete") {
        //Disable Button while performing updates so that user cannot double click
        await startButton.disabled(true);

        //Get Access Token
        const { access_token } = await auth.getAccessToken();

        if (!access_token) {
            throw new Error("Access token is undefined or empty.");
        } else {
            console.log("Access token granted.");
        }

        //Get Loan ID
        const loanId = await loan.getField("GUID");
        console.log("Loan GUID: ", loanId);

        try {
            //Get all tasks
            const taskResponse = await http.get("https://api.elliemae.com/workflow/v1/tasks?loanid=" + loanId + "&metadata=true",
                "Bearer " + access_token);

            if (!taskResponse.ok) {
                throw new Error(`Error fetching api details: ${taskResponse.statusText}`);
            } else {
                console.log("Fetch Details:", taskResponse);
            }

            //Loop array to find task data 
            var myArray = taskResponse.body;
            var target = -1;
            for (let i = 0; i < myArray.length; i++) {
                if (myArray[i].name === taskName && myArray[i].status === "NOT_STARTED") {
                    target = i;
                    break;
                }
            }

            console.log("Target: ", target);

            if (target === -1) {
                //grab task template id to create task
                const templateResp = await http.get("https://api.elliemae.com/workflow/v1/templates/task/items"
                    , "Bearer " + access_token);

                if (!templateResp) {
                    throw new Error(`Error finding template id: ${templateResp.statusText}`);
                } else {
                    console.log("Task Template Details:", templateResp);
                }

                var myArray2 = templateResp.body;
                var target2;
                for (let i = 0; i < myArray2.length; i++) {
                    if (myArray2[i].name === taskName) {
                        target2 = i;
                        break;
                    }
                }

                const templateId = templateResp.body[target2].id;
                const templateName = templateResp.body[target2].name;
                console.log("Template ID:", templateId);
                console.log("Task Name:", templateName);

                //throw new Error("Error fetching target task ID.");
                const postResp = await http.post("https://api.elliemae.com/workflow/v1/tasks?view=entity&templateId=" + templateId,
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
                    }
                    , "Bearer " + access_token);

                if (!postResp.ok) {
                    throw new Error(`Error adding task: ${postResp.statusText}`);
                } else {
                    console.log("Post Reponse: ", postResp);
                    console.log("Task created: ", templateName);
                }
            } else {
                //Get Task ID
                const taskId = await taskResponse.body[target].id;
                console.log("Task ID: ", taskId);

                //Perform PATCH request to update task status/assignee
                const postResp = await http.patch("https://api.elliemae.com/workflow/v1/tasks/" + taskId,
                    {
                        "status": "IN_PROGRESS",
                        "assignee": {
                            "entityId": currentUserId,
                            "entityType": "urn:elli:encompass:user"
                        }
                    }
                    , "Bearer " + access_token);

                if (!postResp.ok) {
                    throw new Error(`Error updating task details: ${postResp.statusText}`);
                }
            }

            //Success Alert
            alert("The " + taskName + " has been updated to In Progress and assigned to you. Please proceed to the Workflow Tasks tool to begin your audit.");
            if (statusValue === "Instrument Validation Complete") {
                //do nothing
            } else {
                await statusTB.value(statusVal);
            }

        } catch (error) {
            // Handle API errors.
            console.error('API call failed:', error);
            alert("Failed to make updates to the audit details. Contact an administrator for assistance.");
            await startButton.disabled(false);
        }
    } else {
        alert("The RM Audit - Initial Collateral has already started or has been completed. Please review the Workflow Tasks tools for details.");
    }
}

async function assignUserToMilestoneRole(roleName, buttonId) {
    const loan = await elli.script.getObject("loan");
    const http = await elli.script.getObject("http");
    const auth = await elli.script.getObject("auth");

    //Get the button control ID
    var startButton = await elli.script.getObject(buttonId);

    //Disable Button while performing updates so that user cannot double click
    await startButton.disabled(true);

    // Get your Access Token
    const { access_token } = await auth.getAccessToken();

    if (!access_token) {
        throw new Error("Access token is undefined or empty.");
    } else {
        console.log("Access token granted.");
    }

    // Get the current loan ID
    const loanId = await loan.getField("GUID");
    console.log("Loan GUID:", loanId);

    try {
        // Fetch user details
        const userResponse = await http.get("https://api.elliemae.com/encompass/v3/loans/" + loanId + "/milestoneFreeRoles",
            "Bearer " + access_token);

        if (!userResponse.ok) {
            throw new Error(`Error fetching user details: ${userResponse.statusText}`);
        } else {
            console.log("Fetch Details:", userResponse);
        }

        const authUser = await auth.getUser();
        const currentUserId = await authUser.id;
        console.log("UserID:", currentUserId);

        //loop array and find role name target
        var myArray = userResponse.body;
        var target;
        for (let i = 0; i < myArray.length; i++) {
            if (myArray[i].loanAssociate.role.entityName === roleName) {
                target = i;
                break;
            }
        }

        console.log("Target: ", target);

        // Construct the payload to update the milestone-free role.
        const milestoneFreeRoleId = userResponse.body[target].id;
        const msFreeRoleName = userResponse.body[target].loanAssociate.role.entityName;
        console.log("Role ID:", milestoneFreeRoleId);
        console.log("Role:", msFreeRoleName);

        // Perform the PATCH request to update the free role.
        const postResp = await http.patch("https://api.elliemae.com/encompass/v3/loans/" + loanId + "/milestoneFreeRoles",
            [
                {
                    "id": milestoneFreeRoleId,
                    "loanAssociate": {
                        "loanAssociateType": "User",
                        "user": {
                            "entityId": currentUserId,
                            "entityType": "User"
                        }
                    }
                }
            ]
            , "Bearer " + access_token);

        if (!postResp.ok) {
            throw new Error(`Error updating milestone free role: ${postResp.statusText}`);
        }

        // Handle success: Notify the user and refresh the loan data.
        alert("The " + roleName + " has been successfully updated in the File Contacts.");

    } catch (error) {
        // Handle API errors.
        console.error('API call failed:', error);
        alert("Failed to update " + roleName + " in File Contacts. Contact an administrator for assistance.");
    }
}

async function auditTypePreInv() {
    const loan = await elli.script.getObject("loan");
    var loanType = await loan.getField("1172");
    var product = await loan.getField("1401");
    var lienPosition = await loan.getField("420");
    var auditType;

    if (loanType === "Conventional" && product.charAt(0) !== "N" && lienPosition === "FirstLien") {
        auditType = "PC Audit - Pre-Investor (Agency)"
    } else if (lienPosition === "SecondLien") {
        auditType = "PC Audit - Closed-End Seconds"
    } else if (product.charAt(0) === "N") {
        auditType = "PC Audit - Pre-Investor (Non-Agency)"
    }

    await taskUpdate(auditType, "preInvStart_Button", "auditStatus_TextBox", "Audit Started");
}

async function loanSave() {
    const loan = await elli.script.getObject("loan");
    await loan.commit();
}