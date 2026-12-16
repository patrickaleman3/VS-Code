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
        }
    }
    , "Bearer " + access_token);

if (!postResp.ok) {
    throw new Error(`Error adding task: ${postResp.statusText}`);
} else {
    console.log("Post Reponse: ",postResp);
    console.log("Task created: ", templateName);
}



CX.RM.AUDIT.STATUS
CX.RECORDINGFEEAUDITSTATUS
CX.CDAUDITSTATUS
CX.RM.FC.AUDITSTATUS
CX.PC.PREINVESTORAUDITSTATUS
