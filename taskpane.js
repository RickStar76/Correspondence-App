let projects = [];

Office.onReady(() => {
    loadProjects();

    document.getElementById("send-button").addEventListener("click", onSendClicked);
});

async function loadProjects() {
    const select = document.getElementById("project-select");
    const status = document.getElementById("status-message");

    try {
        // config.json lives next to this file on the same host, so a relative
        // fetch works both on GitHub Pages and in local testing.
        const response = await fetch("config.json", { cache: "no-store" });
        if (!response.ok) {
            throw new Error(`Failed to load config.json (HTTP ${response.status})`);
        }

        const config = await response.json();
        projects = Array.isArray(config.projects) ? config.projects : [];

        if (projects.length === 0) {
            throw new Error("config.json has no projects listed.");
        }

        select.innerHTML = "";
        projects.forEach((project, index) => {
            const option = document.createElement("option");
            option.value = String(index);
            option.textContent = project.name;
            select.appendChild(option);
        });

        select.disabled = false;
        document.getElementById("send-button").disabled = false;
    } catch (error) {
        status.textContent = `Could not load project list: ${error.message}`;
        select.innerHTML = "<option>No projects available</option>";
    }
}

function onSendClicked() {
    const status = document.getElementById("status-message");
    status.className = "";
    status.textContent = "";

    const select = document.getElementById("project-select");
    const project = projects[Number(select.value)];

    if (!project || !project.correspondenceEmail) {
        status.textContent = "Selected project has no Correspondence email address configured.";
        return;
    }

    const note = document.getElementById("note-input").value;

    const options = note ? { comment: note } : undefined;

    Office.context.mailbox.item.forward(
        [project.correspondenceEmail],
        options,
        (result) => {
            if (result.status === Office.AsyncResultStatus.Succeeded) {
                status.className = "success";
                status.textContent = `Forward window opened, addressed to ${project.name}'s Correspondence inbox. Review and click Send in Outlook to finish.`;
            } else {
                status.textContent = `Could not open the forward window: ${result.error ? result.error.message : "unknown error"}`;
            }
        }
    );
}
