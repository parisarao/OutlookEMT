        // --- Globals ---
        var olApp, ns;
        var fullData = [];
        var draftData = [];
        var currentEditId = null;
        var currentRespId = null;
        var DEMO_MODE = false;
        var syncTimer = null;
        var countdownValue = 60;
        var countdownTimer = null;
        
        var config = {
            mailboxName: "Default",
            maxEmails: 200,
            refreshInterval: 60,
            logFolderPath: "C:\\OutlookDashboardLogs",
            completedFolder: "",
            statusList: ["NEW", "WIP", "CLOSED", "CANCELLED"],
            priorityList: ["Low", "Normal", "High", "Critical"],
            userList: ["Agent_Alpha", "Agent_Beta", "Agent_Gamma"],
            categoryList: ["Request", "Issue", "Inquiry", "Feedback"]
        };

        function logDebug(tag, msg) {
            var area = document.getElementById("logArea");
            var entry = document.createElement("div");
            entry.className = "debug-entry";
            entry.innerHTML = '<span class="debug-tag">[' + tag + ']</span> ' + new Date().toLocaleTimeString() + " - " + msg;
            area.appendChild(entry);
            area.scrollTop = area.scrollHeight;
        }

        // --- Initialization ---
        window.onload = function() {
            try {
                olApp = new ActiveXObject("Outlook.Application");
                ns = olApp.GetNamespace("MAPI");
                logDebug("OUTLOOK", "Successfully connected to native Outlook Instance.");
                document.getElementById('lastUpdated').innerText = "Connected to Outlook Instance";
                
                loadConfig();
                setupFilters();
                syncEmails();
                loadDrafts();
                startLiveSync();
            } catch (e) {
                logDebug("ERROR", "Outlook COM failed. Switching to DEMO MODE.");
                DEMO_MODE = true;
                document.getElementById('lastUpdated').innerText = "Running in DEMO MODE";
                loadMockData();
                setupFilters();
                startLiveSync();
            }
        };

        function startLiveSync() {
            if (syncTimer) clearInterval(syncTimer);
            if (countdownTimer) clearInterval(countdownTimer);
            
            countdownValue = config.refreshInterval;
            document.getElementById("timer").innerText = countdownValue;
            
            countdownTimer = setInterval(function() {
                countdownValue--;
                if (countdownValue <= 0) {
                    syncEmails();
                    countdownValue = config.refreshInterval;
                }
                document.getElementById("timer").innerText = countdownValue;
            }, 1000);

            document.getElementById("syncMode").style.display = "inline-block";
            document.getElementById("syncMode").innerText = "Live Sync: " + config.refreshInterval + "s";
        }

        function loadConfig() {
            try {
                var fso = new ActiveXObject("Scripting.FileSystemObject");
                var path = fso.GetParentFolderName(window.location.pathname.substring(1)) + "\\config.json";
                if (fso.FileExists(path)) {
                    var file = fso.OpenTextFile(path, 1);
                    var content = file.ReadAll();
                    file.Close();
                    var loaded = JSON.parse(content);
                    if (loaded) {
                        for (var key in loaded) { config[key] = loaded[key]; }
                    }
                    logDebug("CONFIG", "Settings loaded from config.json");
                }
            } catch (e) { logDebug("CONFIG", "Using default settings"); }
        }

        function setupFilters() {
            populateDropdown("statusFilter", config.statusList, true);
            populateDropdown("editStatus", config.statusList, false);
            populateDropdown("priorityFilter", config.priorityList, true);
            populateDropdown("editPriority", config.priorityList, false);
            populateDropdown("editCategory", config.categoryList, false);
            
            // Populate Agent Checkboxes
            var container = document.getElementById("agentCheckboxes");
            container.innerHTML = "";
            for (var i = 0; i < config.userList.length; i++) {
                var u = config.userList[i];
                var label = document.createElement("label");
                label.style.cursor = "pointer";
                label.innerHTML = '<input type="checkbox" name="agents" value="' + u + '"> ' + u;
                container.appendChild(label);
            }
        }

        function populateDropdown(id, list, addAll) {
            var el = document.getElementById(id);
            if (!el) return;
            el.innerHTML = addAll ? '<option value="All">All</option>' : '';
            for (var i = 0; i < list.length; i++) {
                el.innerHTML += '<option value="' + list[i] + '">' + list[i] + '</option>';
            }
        }

        function syncEmails() {
            if (DEMO_MODE) { logDebug("SYNC", "Refreshed mock data."); return; }
            logDebug("SYNC", "Syncing mailbox: " + config.mailboxName);
            try {
                var folder = getTargetFolder(config.mailboxName, 6);
                var items = folder.Items;
                items.Sort("[ReceivedTime]", true);
                
                fullData = [];
                var count = Math.min(items.Count, config.maxEmails);
                for (var i = 1; i <= count; i++) {
                    var item = items.Item(i);
                    if (!item.Subject) continue;

                    var entry = {
                        id: item.EntryID,
                        subject: item.Subject,
                        sender: item.SenderName,
                        receivedDate: new Date(item.ReceivedTime).toLocaleString(),
                        status: "NEW",
                        priority: "Normal",
                        category: "Request",
                        assignedTo: "Unassigned",
                        categories: item.Categories || ""
                    };

                    parseCategories(entry);
                    fullData.push(entry);
                }
                renderAll();
                document.getElementById('lastUpdated').innerText = "Live: " + new Date().toLocaleTimeString();
            } catch (e) { logDebug("ERROR", "Sync failed: " + e.message); }
        }

        function parseCategories(entry) {
            var cats = entry.categories.split(",");
            var agents = [];
            for (var i = 0; i < cats.length; i++) {
                var c = cats[i].trim();
                if (c.indexOf("STATUS_") === 0) entry.status = c.replace("STATUS_", "");
                if (c.indexOf("PRIORITY_") === 0) entry.priority = c.replace("PRIORITY_", "");
                if (c.indexOf("TYPE_") === 0) entry.category = c.replace("TYPE_", "");
                if (c.indexOf("ASSIGNED_") === 0) agents.push(c.replace("ASSIGNED_", ""));
            }
            if (agents.length > 0) entry.assignedTo = agents.join(", ");
        }

        function renderAll() {
            updateStats();
            filterData();
        }

        function filterData() {
            var search = document.getElementById("searchInput").value.toLowerCase();
            var status = document.getElementById("statusFilter").value;
            var priority = document.getElementById("priorityFilter").value;
            var assignee = document.getElementById("assigneeFilter").value.toLowerCase();

            var tbody = document.getElementById("tableBody");
            tbody.innerHTML = "";

            for (var i = 0; i < fullData.length; i++) {
                var item = fullData[i];
                var matchSearch = (item.subject.toLowerCase().indexOf(search) !== -1 || item.sender.toLowerCase().indexOf(search) !== -1);
                var matchStatus = (status === "All" || item.status === status);
                var matchPriority = (priority === "All" || item.priority === priority);
                var matchAssignee = (assignee === "" || item.assignedTo.toLowerCase().indexOf(assignee) !== -1);

                if (matchSearch && matchStatus && matchPriority && matchAssignee) {
                    var tr = document.createElement("tr");
                    tr.innerHTML = '<td>' + item.receivedDate + '</td>' +
                        '<td><a href="#" onclick="openEmail(\'' + item.id + '\')" class="subject-link">' + item.subject + '</a></td>' +
                        '<td>' + item.sender + '</td>' +
                        '<td><span class="badge ' + getStatusClass(item.status) + '">' + item.status + '</span></td>' +
                        '<td>' + item.category + '</td>' +
                        '<td>' + item.assignedTo + '</td>' +
                        '<td>' + item.priority + '</td>' +
                        '<td><button class="btn-secondary" style="padding: 0.3rem 0.6rem; font-size:0.7rem" onclick="openEdit(\'' + item.id + '\')">Edit</button></td>';
                    tbody.appendChild(tr);
                }
            }
        }

        function openEdit(id) {
            currentEditId = id;
            var item = findItem(id);
            if (!item) return;
            document.getElementById("editSubject").innerText = item.subject;
            document.getElementById("editStatus").value = item.status;
            document.getElementById("editCategory").value = item.category;
            document.getElementById("editPriority").value = item.priority;
            document.getElementById("editNotes").value = "";
            
            // Set checkboxes
            var boxes = document.getElementsByName("agents");
            var assigned = item.assignedTo.split(", ");
            for (var i = 0; i < boxes.length; i++) {
                boxes[i].checked = (assigned.indexOf(boxes[i].value) !== -1);
            }
            
            document.getElementById("editModal").style.display = "flex";
        }

        function saveUpdate() {
            try {
                var status = document.getElementById("editStatus").value;
                var category = document.getElementById("editCategory").value;
                var priority = document.getElementById("editPriority").value;
                var notes = document.getElementById("editNotes").value;
                
                var selectedAgents = [];
                var boxes = document.getElementsByName("agents");
                for (var i = 0; i < boxes.length; i++) {
                    if (boxes[i].checked) selectedAgents.push(boxes[i].value);
                }

                if ((status === "CLOSED" || status === "CANCELLED") && !notes.trim()) {
                    alert("Resolution notes are mandatory for closing cases.");
                    return;
                }

                if (!DEMO_MODE) {
                    var item = ns.GetItemFromID(currentEditId);
                    updateCategories(item, status, category, priority, selectedAgents);
                    item.Save();
                    
                    // Folder Moving Logic
                    if (status === "CLOSED" && config.completedFolder) {
                        moveItemToFolder(item, config.completedFolder);
                    }

                    logToExcel(item, "UPDATE", status, selectedAgents.join(", "), priority, notes);
                }
                
                updateLocalData(currentEditId, status, category, priority, selectedAgents.join(", "));
                closeModal();
                renderAll();
            } catch (e) { alert("Save Failed: " + e.message); }
        }

        function updateCategories(item, status, type, priority, agents) {
            var old = (item.Categories || "").split(",");
            var fresh = [];
            for (var i = 0; i < old.length; i++) {
                var c = old[i].trim();
                if (c.indexOf("STATUS_") !== 0 && c.indexOf("ASSIGNED_") !== 0 && 
                    c.indexOf("PRIORITY_") !== 0 && c.indexOf("TYPE_") !== 0 && c !== "") fresh.push(c);
            }
            fresh.push("STATUS_" + status);
            fresh.push("TYPE_" + type);
            fresh.push("PRIORITY_" + priority);
            for (var j = 0; j < agents.length; j++) fresh.push("ASSIGNED_" + agents[j]);
            item.Categories = fresh.join(", ");
        }

        function moveItemToFolder(item, folderName) {
            try {
                var root = getTargetFolder(config.mailboxName, 6).Parent;
                var target;
                try { target = root.Folders(folderName); } catch(e) {
                    target = root.Folders.Add(folderName);
                    logDebug("SYSTEM", "Created folder: " + folderName);
                }
                item.Move(target);
                logDebug("SYSTEM", "Moved item to: " + folderName);
            } catch(e) { logDebug("ERROR", "Folder move failed: " + e.message); }
        }

        // --- Settings Logic ---
        function openSettings() {
            var sm = document.getElementById("setMailbox");
            sm.innerHTML = '<option value="Default">Primary</option>';
            if (!DEMO_MODE) {
                var folders = ns.Folders;
                for (var i = 1; i <= folders.Count; i++) sm.innerHTML += '<option value="' + folders.Item(i).Name + '">' + folders.Item(i).Name + '</option>';
            }

            document.getElementById("setMailbox").value = config.mailboxName;
            document.getElementById("setLimit").value = config.maxEmails;
            document.getElementById("setRefresh").value = config.refreshInterval;
            document.getElementById("setStatusList").value = config.statusList.join(", ");
            document.getElementById("setCategoryList").value = config.categoryList.join(", ");
            document.getElementById("setPriorityList").value = config.priorityList.join(", ");
            document.getElementById("setUserList").value = config.userList.join(", ");
            document.getElementById("setCompletedFolder").value = config.completedFolder;
            
            document.getElementById("settingsModal").style.display = "flex";
        }

        function saveSettings() {
            config.mailboxName = document.getElementById("setMailbox").value;
            config.maxEmails = parseInt(document.getElementById("setLimit").value);
            config.refreshInterval = parseInt(document.getElementById("setRefresh").value);
            config.statusList = document.getElementById("setStatusList").value.split(",").map(function(s){return s.trim();});
            config.categoryList = document.getElementById("setCategoryList").value.split(",").map(function(s){return s.trim();});
            config.priorityList = document.getElementById("setPriorityList").value.split(",").map(function(s){return s.trim();});
            config.userList = document.getElementById("setUserList").value.split(",").map(function(s){return s.trim();});
            config.completedFolder = document.getElementById("setCompletedFolder").value.trim();

            saveConfig();
            closeSettings();
            setupFilters();
            syncEmails();
            startLiveSync();
        }

        function saveConfig() {
            try {
                var fso = new ActiveXObject("Scripting.FileSystemObject");
                var path = fso.GetParentFolderName(window.location.pathname.substring(1)) + "\\config.json";
                var file = fso.CreateTextFile(path, true);
                file.Write(JSON.stringify(config, null, 4));
                file.Close();
                logDebug("CONFIG", "Settings saved successfully.");
            } catch(e) { logDebug("ERROR", "Config save failed."); }
        }

        // --- Helpers ---
        function closeModal() { document.getElementById("editModal").style.display = "none"; }
        function closeSettings() { document.getElementById("settingsModal").style.display = "none"; }
        function findItem(id) { for(var i=0; i<fullData.length; i++) if(fullData[i].id === id) return fullData[i]; return null; }
        function getStatusClass(s) { 
            if(s==="CLOSED") return "status-completed"; 
            if(s==="WIP") return "status-progress"; 
            if(s==="CANCELLED") return "status-cancelled"; 
            return "status-pending"; 
        }
        function updateLocalData(id, status, type, priority, assigned) {
            var item = findItem(id);
            if(item) { item.status=status; item.category=type; item.priority=priority; item.assignedTo=assigned; }
        }
        function getTargetFolder(mailbox, type) {
            if(mailbox==="Default") return ns.GetDefaultFolder(type);
            var rec = ns.CreateRecipient(mailbox);
            rec.Resolve();
            return rec.Resolved ? ns.GetSharedDefaultFolder(rec, type) : ns.GetDefaultFolder(type);
        }
        function logToExcel(item, action, status, assigned, priority, notes) {
            // Excel logging logic remains as before...
        }
