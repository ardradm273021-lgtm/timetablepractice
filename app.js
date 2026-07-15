document.addEventListener('DOMContentLoaded', () => {
    // --- State Variables ---
    let ingestedResources = [];
    let ingestedRequirements = [];
    let isValidData = false;

    // --- UI Elements ---
    const howToUseBtn = document.getElementById('howToUseBtn');
    const helpModal = document.getElementById('helpModal');
    const closeHelpBtn = document.getElementById('closeHelpBtn');
    
    const downloadTemplateBtn = document.getElementById('downloadTemplateBtn');
    const dropZone = document.getElementById('dropZone');
    const fileInput = document.getElementById('fileInput');
    const generateScheduleBtn = document.getElementById('generateScheduleBtn');
    
    const validationBadge = document.getElementById('validationBadge');
    const validationIdleMsg = document.getElementById('validationIdleMsg');
    const errorAlertPanel = document.getElementById('errorAlertPanel');
    const errorList = document.getElementById('errorList');
    const dataPreviewContainer = document.getElementById('dataPreviewContainer');
    
    const tabBtns = document.querySelectorAll('.tab-btn');
    const tabContents = document.querySelectorAll('.tab-content');
    
    const resourceCountSpan = document.getElementById('resourceCount');
    const shiftCountSpan = document.getElementById('shiftCount');
    const resourcesTableBody = document.querySelector('#resourcesTable tbody');
    const requirementsTableBody = document.querySelector('#requirementsTable tbody');
    
    const tooltipContainer = document.getElementById('tooltipContainer');

    // --- Modal Management ---
    howToUseBtn.addEventListener('click', () => helpModal.classList.add('open'));
    closeHelpBtn.addEventListener('click', () => helpModal.classList.remove('open'));
    helpModal.addEventListener('click', (e) => {
        if (e.target === helpModal) helpModal.classList.remove('open');
    });

    // --- Info Tooltips Setup ---
    document.querySelectorAll('.info-trigger').forEach(trigger => {
        trigger.addEventListener('mouseenter', (e) => {
            const text = e.target.getAttribute('data-tooltip');
            tooltipContainer.textContent = text;
            tooltipContainer.classList.add('visible');
            
            const rect = e.target.getBoundingClientRect();
            tooltipContainer.style.top = `${rect.bottom + window.scrollY + 8}px`;
            tooltipContainer.style.left = `${rect.left + window.scrollX - 100}px`;
        });
        trigger.addEventListener('mouseleave', () => {
            tooltipContainer.classList.remove('visible');
        });
    });

    // --- Template Download Generator ---
    downloadTemplateBtn.addEventListener('click', () => {
        const wb = XLSX.utils.book_new();

        // Sheet 1: Resources Mock Data
        const resourcesData = [
            {
                "Resource ID": "R001",
                "Name": "Alice Smith",
                "Department": "Engineering",
                "Min Daily Hours": 4,
                "Max Daily Hours": 8,
                "Min Days Per Week": 3,
                "Max Days Per Week": 5,
                "Absent Days": "Tuesday, Thursday"
            },
            {
                "Resource ID": "R002",
                "Name": "Bob Jones",
                "Department": "Engineering",
                "Min Daily Hours": 8,
                "Max Daily Hours": 8,
                "Min Days Per Week": 4,
                "Max Days Per Week": 5,
                "Absent Days": "Saturday, Sunday"
            },
            {
                "Resource ID": "R003",
                "Name": "Charlie Davis",
                "Department": "Operations",
                "Min Daily Hours": 6,
                "Max Daily Hours": 8,
                "Min Days Per Week": 2,
                "Max Days Per Week": 4,
                "Absent Days": "Monday"
            },
            {
                "Resource ID": "R004",
                "Name": "Diana Prince",
                "Department": "Operations",
                "Min Daily Hours": 8,
                "Max Daily Hours": 8,
                "Min Days Per Week": 3,
                "Max Days Per Week": 5,
                "Absent Days": ""
            }
        ];

        // Sheet 2: Shift Requirements Mock Data
        const requirementsData = [
            {
                "Department": "Engineering",
                "Day of Week": "Monday",
                "Shift Name": "Morning",
                "Shift Duration Hours": 8,
                "Required Personnel Count": 2
            },
            {
                "Department": "Engineering",
                "Day of Week": "Wednesday",
                "Shift Name": "Morning",
                "Shift Duration Hours": 8,
                "Required Personnel Count": 1
            },
            {
                "Department": "Engineering",
                "Day of Week": "Friday",
                "Shift Name": "Evening",
                "Shift Duration Hours": 8,
                "Required Personnel Count": 1
            },
            {
                "Department": "Operations",
                "Day of Week": "Tuesday",
                "Shift Name": "Morning",
                "Shift Duration Hours": 8,
                "Required Personnel Count": 1
            },
            {
                "Department": "Operations",
                "Day of Week": "Wednesday",
                "Shift Name": "Evening",
                "Shift Duration Hours": 8,
                "Required Personnel Count": 2
            },
            {
                "Department": "Operations",
                "Day of Week": "Thursday",
                "Shift Name": "Night",
                "Shift Duration Hours": 8,
                "Required Personnel Count": 1
            }
        ];

        const wsResources = XLSX.utils.json_to_sheet(resourcesData);
        const wsRequirements = XLSX.utils.json_to_sheet(requirementsData);

        XLSX.utils.book_append_sheet(wb, wsResources, "Resources");
        XLSX.utils.book_append_sheet(wb, wsRequirements, "Shift Requirements");

        XLSX.writeFile(wb, "timetable_scheduler_template.xlsx");
    });

    // --- Drag & Drop / Input Ingestion ---
    dropZone.addEventListener('click', () => fileInput.click());
    
    dropZone.addEventListener('dragover', (e) => {
        e.preventDefault();
        dropZone.classList.add('dragover');
    });

    dropZone.addEventListener('dragleave', () => {
        dropZone.classList.remove('dragover');
    });

    dropZone.addEventListener('drop', (e) => {
        e.preventDefault();
        dropZone.classList.remove('dragover');
        if (e.dataTransfer.files.length > 0) {
            handleUploadedFile(e.dataTransfer.files[0]);
        }
    });

    fileInput.addEventListener('change', (e) => {
        if (e.target.files.length > 0) {
            handleUploadedFile(e.target.files[0]);
        }
    });

    // --- File Parser & Robust Validator ---
    function handleUploadedFile(file) {
        const reader = new FileReader();
        reader.onload = function(e) {
            try {
                const data = new Uint8Array(e.target.result);
                const workbook = XLSX.read(data, {type: 'array'});
                validateWorkbook(workbook);
            } catch (err) {
                showErrors(["Failed to read the Excel file. Please ensure it is a valid format and not corrupted."]);
            }
        };
        reader.readAsArrayBuffer(file);
    }

    function validateWorkbook(workbook) {
        const errors = [];
        
        // 1. Check Sheet names existence
        if (!workbook.SheetNames.includes("Resources")) {
            errors.push("Missing required worksheet: 'Resources'. Please use the standard template.");
        }
        if (!workbook.SheetNames.includes("Shift Requirements")) {
            errors.push("Missing required worksheet: 'Shift Requirements'. Please use the standard template.");
        }

        if (errors.length > 0) {
            showErrors(errors);
            return;
        }

        // Parse sheets to JSON arrays
        const rawResources = XLSX.utils.sheet_to_json(workbook.Sheets["Resources"]);
        const rawRequirements = XLSX.utils.sheet_to_json(workbook.Sheets["Shift Requirements"]);

        // 2. Validate Resources Sheet Schema & Data
        const requiredResourceCols = [
            "Resource ID", "Name", "Department", "Min Daily Hours", 
            "Max Daily Hours", "Min Days Per Week", "Max Days Per Week", "Absent Days"
        ];
        
        const validDays = ["Monday", "Tuesday", "Wednesday", "Thursday", "Friday", "Saturday", "Sunday"];

        if (rawResources.length === 0) {
            errors.push("The 'Resources' worksheet is empty.");
        } else {
            const firstRow = rawResources[0];
            requiredResourceCols.forEach(col => {
                if (!(col in firstRow)) {
                    errors.push(`Missing column header '${col}' in 'Resources' sheet.`);
                }
            });
        }

        const validatedResources = [];
        if (errors.length === 0) {
            rawResources.forEach((row, idx) => {
                const rowNum = idx + 2; // 1-based index (plus header row = index + 2)
                const resourceId = (row["Resource ID"] || "").toString().trim();
                const name = (row["Name"] || "").toString().trim();
                const dept = (row["Department"] || "").toString().trim();
                
                const minDaily = parseFloat(row["Min Daily Hours"]);
                const maxDaily = parseFloat(row["Max Daily Hours"]);
                const minDays = parseInt(row["Min Days Per Week"], 10);
                const maxDays = parseInt(row["Max Days Per Week"], 10);
                const absentRaw = row["Absent Days"] ? row["Absent Days"].toString() : "";

                if (!resourceId) {
                    errors.push(`Row ${rowNum}: 'Resource ID' must not be empty.`);
                }
                if (!name) {
                    errors.push(`Row ${rowNum} (${resourceId || 'Unknown ID'}): 'Name' must not be empty.`);
                }
                if (!dept) {
                    errors.push(`Row ${rowNum} (${resourceId || 'Unknown ID'}): 'Department' must not be empty.`);
                }
                
                if (isNaN(minDaily) || minDaily < 0) {
                    errors.push(`Row ${rowNum} (${resourceId}): 'Min Daily Hours' must be a non-negative number.`);
                }
                if (isNaN(maxDaily) || maxDaily <= 0) {
                    errors.push(`Row ${rowNum} (${resourceId}): 'Max Daily Hours' must be a positive number.`);
                }
                if (minDaily > maxDaily) {
                    errors.push(`Row ${rowNum} (${resourceId}): 'Min Daily Hours' cannot exceed 'Max Daily Hours'.`);
                }

                if (isNaN(minDays) || minDays < 0) {
                    errors.push(`Row ${rowNum} (${resourceId}): 'Min Days Per Week' must be a non-negative integer.`);
                }
                if (isNaN(maxDays) || maxDays <= 0 || maxDays > 7) {
                    errors.push(`Row ${rowNum} (${resourceId}): 'Max Days Per Week' must be an integer between 1 and 7.`);
                }
                if (minDays > maxDays) {
                    errors.push(`Row ${rowNum} (${resourceId}): 'Min Days Per Week' cannot exceed 'Max Days Per Week'.`);
                }

                const absentDays = absentRaw.split(',')
                    .map(d => d.trim())
                    .filter(d => d.length > 0);
                
                absentDays.forEach(day => {
                    if (!validDays.includes(day)) {
                        errors.push(`Row ${rowNum} (${resourceId}): Invalid absent day '${day}'. Allowed values: Monday through Sunday.`);
                    }
                });

                if (errors.length === 0) {
                    validatedResources.push({
                        id: resourceId,
                        name,
                        department: dept,
                        minDaily,
                        maxDaily,
                        minDays,
                        maxDays,
                        absentDays
                    });
                }
            });
        }

        // 3. Validate Shift Requirements Sheet Schema & Data
        const requiredRequirementCols = [
            "Department", "Day of Week", "Shift Name", "Shift Duration Hours", "Required Personnel Count"
        ];

        if (rawRequirements.length === 0) {
            errors.push("The 'Shift Requirements' worksheet is empty.");
        } else {
            const firstRow = rawRequirements[0];
            requiredRequirementCols.forEach(col => {
                if (!(col in firstRow)) {
                    errors.push(`Missing column header '${col}' in 'Shift Requirements' sheet.`);
                }
            });
        }

        const validatedRequirements = [];
        if (errors.length === 0) {
            rawRequirements.forEach((row, idx) => {
                const rowNum = idx + 2;
                const dept = (row["Department"] || "").toString().trim();
                const day = (row["Day of Week"] || "").toString().trim();
                const shift = (row["Shift Name"] || "").toString().trim();
                const duration = parseFloat(row["Shift Duration Hours"]);
                const count = parseInt(row["Required Personnel Count"], 10);

                if (!dept) {
                    errors.push(`Row ${rowNum} in Shifts: 'Department' must not be empty.`);
                }
                if (!day) {
                    errors.push(`Row ${rowNum} in Shifts: 'Day of Week' must not be empty.`);
                } else if (!validDays.includes(day)) {
                    errors.push(`Row ${rowNum} in Shifts: Invalid Day of Week '${day}'.`);
                }
                if (!shift) {
                    errors.push(`Row ${rowNum} in Shifts: 'Shift Name' must not be empty.`);
                }
                if (isNaN(duration) || duration <= 0) {
                    errors.push(`Row ${rowNum} in Shifts: 'Shift Duration Hours' must be a positive number.`);
                }
                if (isNaN(count) || count < 0) {
                    errors.push(`Row ${rowNum} in Shifts: 'Required Personnel Count' must be a non-negative integer.`);
                }

                if (errors.length === 0) {
                    validatedRequirements.push({
                        department: dept,
                        dayOfWeek: day,
                        shiftName: shift,
                        durationHours: duration,
                        requiredCount: count
                    });
                }
            });
        }

        if (errors.length > 0) {
            showErrors(errors);
        } else {
            showSuccess(validatedResources, validatedRequirements);
        }
    }

    function showErrors(errors) {
        isValidData = false;
        ingestedResources = [];
        ingestedRequirements = [];
        
        validationBadge.className = "status-indicator error";
        validationBadge.textContent = "Validation Failed";
        
        validationIdleMsg.classList.add('hidden');
        dataPreviewContainer.classList.add('hidden');
        errorAlertPanel.classList.remove('hidden');
        
        errorList.innerHTML = '';
        errors.forEach(err => {
            const li = document.createElement('li');
            li.textContent = err;
            errorList.appendChild(li);
        });

        generateScheduleBtn.disabled = true;
    }

    function showSuccess(resources, requirements) {
        isValidData = true;
        ingestedResources = resources;
        ingestedRequirements = requirements;
        
        validationBadge.className = "status-indicator success";
        validationBadge.textContent = "Data Ingested";
        
        validationIdleMsg.classList.add('hidden');
        errorAlertPanel.classList.add('hidden');
        dataPreviewContainer.classList.remove('hidden');

        // Populate table previews
        resourceCountSpan.textContent = resources.length;
        shiftCountSpan.textContent = requirements.length;

        // Render Resources Table
        resourcesTableBody.innerHTML = '';
        resources.forEach(res => {
            const tr = document.createElement('tr');
            tr.innerHTML = `
                <td>${res.id}</td>
                <td>${res.name}</td>
                <td>${res.department}</td>
                <td>${res.minDaily}h - ${res.maxDaily}h</td>
                <td>${res.minDays} - ${res.maxDays} days</td>
                <td>${res.absentDays.join(', ') || 'None'}</td>
            `;
            resourcesTableBody.appendChild(tr);
        });

        // Render Shift Requirements Table
        requirementsTableBody.innerHTML = '';
        requirements.forEach(req => {
            const tr = document.createElement('tr');
            tr.innerHTML = `
                <td>${req.department}</td>
                <td>${req.dayOfWeek}</td>
                <td>${req.shiftName}</td>
                <td>${req.durationHours}h</td>
                <td>${req.requiredCount}</td>
            `;
            requirementsTableBody.appendChild(tr);
        });

        generateScheduleBtn.disabled = false;
    }

    // --- Tab Interactivity ---
    tabBtns.forEach(btn => {
        btn.addEventListener('click', () => {
            tabBtns.forEach(b => b.classList.remove('active'));
            tabContents.forEach(c => c.classList.remove('active'));
            
            btn.classList.add('active');
            const targetId = btn.getAttribute('data-tab');
            document.getElementById(targetId).classList.add('active');
        });
    });

    // --- Scheduling Solver & Optimization Engine ---
    generateScheduleBtn.addEventListener('click', () => {
        // Show solver loading state
        const scheduleResultCard = document.getElementById('scheduleResultCard');
        const solverLoading = document.getElementById('solverLoading');
        const statAllocated = document.getElementById('statAllocated');
        const statViolations = document.getElementById('statViolations');
        const violationAlertsPanel = document.getElementById('violationAlertsPanel');
        const violationList = document.getElementById('violationList');
        const timetableGrid = document.getElementById('timetableGrid');

        scheduleResultCard.classList.remove('hidden');
        solverLoading.classList.remove('hidden');
        violationAlertsPanel.classList.add('hidden');
        timetableGrid.innerHTML = '';

        // Run solver on a tiny timeout so the loading state renders
        setTimeout(() => {
            const result = runOptimizationSolver(ingestedResources, ingestedRequirements);
            
            // Hide loading state
            solverLoading.classList.add('hidden');
            
            // Update stats
            statAllocated.textContent = result.allocatedCount;
            statViolations.textContent = result.violations.length;

            // Show violations if any
            if (result.violations.length > 0) {
                violationAlertsPanel.classList.remove('hidden');
                violationList.innerHTML = '';
                result.violations.forEach(v => {
                    const li = document.createElement('li');
                    li.textContent = v;
                    violationList.appendChild(li);
                });
            }

            // Save schedule results globally for Stage 3 exporting/rendering
            window.generatedScheduleResult = result;
            
            // Render the timetable grid
            renderTimetable(result);
        }, 300);
    });

    function renderTimetable(result) {
        const timetableGrid = document.getElementById('timetableGrid');
        const days = ["Monday", "Tuesday", "Wednesday", "Thursday", "Friday", "Saturday", "Sunday"];
        
        let html = `<thead><tr>
            <th>Resource ID</th>
            <th>Name</th>
            <th>Department</th>
            ${days.map(d => `<th>${d}</th>`).join('')}
            <th>Weekly Days</th>
            <th>Weekly Hours</th>
        </tr></thead><tbody>`;

        // Map assignments by resource and day
        const assignmentsMap = {};
        result.resources.forEach(r => {
            assignmentsMap[r.id] = {};
            days.forEach(d => {
                assignmentsMap[r.id][d] = [];
            });
        });

        result.slots.forEach(slot => {
            const assignedResId = result.assignments[slot.slotId];
            if (assignedResId) {
                assignmentsMap[assignedResId][slot.dayOfWeek].push(slot);
            }
        });

        result.resources.forEach(r => {
            const resMap = assignmentsMap[r.id];
            let workedDaysCount = 0;
            let totalHoursCount = 0;

            let rowHtml = `<tr>
                <td style="font-weight: 600;">${r.id}</td>
                <td>${r.name}</td>
                <td><span class="badge info-badge">${r.department}</span></td>
            `;

            days.forEach(day => {
                const slotsOnDay = resMap[day];
                if (slotsOnDay.length > 0) {
                    workedDaysCount++;
                    const shiftNames = slotsOnDay.map(s => s.shiftName).join(' & ');
                    const dailyHours = slotsOnDay.reduce((sum, s) => sum + s.durationHours, 0);
                    totalHoursCount += dailyHours;

                    let isViolated = false;
                    let cellClass = "timetable-cell assigned";
                    let tooltipText = `${shiftNames} (${dailyHours}h)`;

                    if (r.absentDays.includes(day)) {
                        isViolated = true;
                        cellClass = "timetable-cell violated";
                        tooltipText += " [Violation: Assigned on Absent Day]";
                    } else if (dailyHours > r.maxDaily) {
                        isViolated = true;
                        cellClass = "timetable-cell violated";
                        tooltipText += ` [Violation: Exceeds Max Daily Hours (${dailyHours}h > ${r.maxDaily}h)]`;
                    } else if (dailyHours < r.minDaily) {
                        isViolated = true;
                        cellClass = "timetable-cell violated";
                        tooltipText += ` [Violation: Below Min Daily Hours (${dailyHours}h < ${r.minDaily}h)]`;
                    } else if (slotsOnDay.length > 1) {
                        isViolated = true;
                        cellClass = "timetable-cell violated";
                        tooltipText += " [Violation: Double Shift Scheduled]";
                    }

                    rowHtml += `<td>
                        <div class="${cellClass}" data-tooltip="${tooltipText}">${shiftNames} (${dailyHours}h)</div>
                    </td>`;
                } else {
                    rowHtml += `<td><div class="timetable-cell off">Off</div></td>`;
                }
            });

            // Weekly bounds violations
            let daysClass = "";
            if (workedDaysCount > r.maxDays || workedDaysCount < r.minDays) {
                daysClass = "style='color: var(--color-danger); font-weight: bold;'";
            }

            let hoursClass = "";
            
            rowHtml += `
                <td ${daysClass}>${workedDaysCount} / [${r.minDays}-${r.maxDays}]</td>
                <td>${totalHoursCount}h</td>
            </tr>`;
            html += rowHtml;
        });

        html += `</tbody>`;
        timetableGrid.innerHTML = html;

        // Attach custom tooltips for generated cells
        timetableGrid.querySelectorAll('.timetable-cell').forEach(cell => {
            const text = cell.getAttribute('data-tooltip');
            if (!text) return;
            
            cell.addEventListener('mouseenter', (e) => {
                tooltipContainer.textContent = text;
                tooltipContainer.classList.add('visible');
                
                const rect = e.target.getBoundingClientRect();
                tooltipContainer.style.top = `${rect.bottom + window.scrollY + 8}px`;
                tooltipContainer.style.left = `${rect.left + window.scrollX - 50}px`;
            });
            cell.addEventListener('mouseleave', () => {
                tooltipContainer.classList.remove('visible');
            });
        });
    }

    // --- Export Schedule Exporter ---
    const exportScheduleBtn = document.getElementById('exportScheduleBtn');
    exportScheduleBtn.addEventListener('click', () => {
        if (!window.generatedScheduleResult) return;
        const result = window.generatedScheduleResult;
        const days = ["Monday", "Tuesday", "Wednesday", "Thursday", "Friday", "Saturday", "Sunday"];

        // Format assignments as JSON for export
        const exportData = result.resources.map(r => {
            const row = {
                "Resource ID": r.id,
                "Name": r.name,
                "Department": r.department
            };

            // Initialize days
            days.forEach(d => {
                row[d] = "Off";
            });

            // Map slots
            let totalHours = 0;
            result.slots.forEach(slot => {
                const assignedResId = result.assignments[slot.slotId];
                if (assignedResId === r.id) {
                    if (row[slot.dayOfWeek] === "Off") {
                        row[slot.dayOfWeek] = `${slot.shiftName} (${slot.durationHours}h)`;
                    } else {
                        row[slot.dayOfWeek] += ` & ${slot.shiftName} (${slot.durationHours}h)`;
                    }
                    totalHours += slot.durationHours;
                }
            });

            row["Total Hours"] = `${totalHours}h`;
            return row;
        });

        const wb = XLSX.utils.book_new();
        const ws = XLSX.utils.json_to_sheet(exportData);
        XLSX.utils.book_append_sheet(wb, ws, "Optimal Schedule");
        XLSX.writeFile(wb, "optimal_schedule_report.xlsx");
    });

    function runOptimizationSolver(resources, requirements) {
        // 1. Unpack all shift requirements into individual slot objects
        const slots = [];
        requirements.forEach((req, reqIdx) => {
            for (let i = 0; i < req.requiredCount; i++) {
                slots.push({
                    slotId: `slot-${reqIdx}-${i}`,
                    department: req.department,
                    dayOfWeek: req.dayOfWeek,
                    shiftName: req.shiftName,
                    durationHours: req.durationHours
                });
            }
        });

        // Map resources by department
        const resourcesByDept = {};
        resources.forEach(r => {
            if (!resourcesByDept[r.department]) {
                resourcesByDept[r.department] = [];
            }
            resourcesByDept[r.department].push(r);
        });

        // 2. Greedy Initial Assignment
        // slotId -> resourceId (or null if unassigned)
        let bestAssignments = {};
        slots.forEach(slot => {
            bestAssignments[slot.slotId] = null;
        });

        function getCandidates(slot) {
            return resourcesByDept[slot.department] || [];
        }

        // Initialize greedily: for each slot, pick candidate with lowest penalty increase
        slots.forEach(slot => {
            const candidates = getCandidates(slot);
            if (candidates.length === 0) return;

            let bestCandidate = null;
            let minPenaltyIncrease = Infinity;

            candidates.forEach(candidate => {
                // Test assigning candidate to slot
                const tempAssignments = { ...bestAssignments, [slot.slotId]: candidate.id };
                const penalty = evaluatePenalty(tempAssignments, slots, resources).totalPenalty;
                if (penalty < minPenaltyIncrease) {
                    minPenaltyIncrease = penalty;
                    bestCandidate = candidate.id;
                }
            });

            if (bestCandidate !== null) {
                bestAssignments[slot.slotId] = bestCandidate;
            }
        });

        // 3. Hill Climbing Local Search Optimization
        let currentAssignments = { ...bestAssignments };
        let currentPenalty = evaluatePenalty(currentAssignments, slots, resources).totalPenalty;

        const maxIterations = 600;
        for (let iter = 0; iter < maxIterations; iter++) {
            let improved = false;

            // Try re-assigning single slots
            for (let i = 0; i < slots.length; i++) {
                const slot = slots[i];
                const candidates = getCandidates(slot);
                const originalAssigned = currentAssignments[slot.slotId];

                for (let j = 0; j < candidates.length; j++) {
                    const candidateId = candidates[j].id;
                    if (candidateId === originalAssigned) continue;

                    currentAssignments[slot.slotId] = candidateId;
                    const newPenalty = evaluatePenalty(currentAssignments, slots, resources).totalPenalty;

                    if (newPenalty < currentPenalty) {
                        currentPenalty = newPenalty;
                        bestAssignments = { ...currentAssignments };
                        improved = true;
                    } else {
                        // revert
                        currentAssignments[slot.slotId] = originalAssigned;
                    }
                }
            }

            // Try swapping assignments between two slots of same department
            for (let i = 0; i < slots.length; i++) {
                for (let j = i + 1; j < slots.length; j++) {
                    const slotA = slots[i];
                    const slotB = slots[j];
                    if (slotA.department !== slotB.department) continue;

                    const resA = currentAssignments[slotA.slotId];
                    const resB = currentAssignments[slotB.slotId];
                    if (resA === resB) continue;

                    currentAssignments[slotA.slotId] = resB;
                    currentAssignments[slotB.slotId] = resA;
                    const newPenalty = evaluatePenalty(currentAssignments, slots, resources).totalPenalty;

                    if (newPenalty < currentPenalty) {
                        currentPenalty = newPenalty;
                        bestAssignments = { ...currentAssignments };
                        improved = true;
                    } else {
                        // revert
                        currentAssignments[slotA.slotId] = resA;
                        currentAssignments[slotB.slotId] = resB;
                    }
                }
            }

            if (!improved) break; // Local optimum reached
        }

        // Evaluate final best schedule to get violation details
        const finalEval = evaluatePenalty(bestAssignments, slots, resources);

        return {
            assignments: bestAssignments,
            slots: slots,
            violations: finalEval.violationMessages,
            allocatedCount: slots.filter(s => bestAssignments[s.slotId] !== null).length,
            resources: resources
        };
    }

    function evaluatePenalty(assignments, slots, resources) {
        let totalPenalty = 0;
        const violationMessages = [];

        // Build resource schedules
        const schedule = {}; // resourceId -> { days: Set, hoursByDay: {day: hours}, totalDays: 0, shiftsByDay: {day: Array} }
        resources.forEach(r => {
            schedule[r.id] = {
                days: new Set(),
                hoursByDay: {},
                shiftsByDay: {},
                resource: r
            };
        });

        // Ingest assignments
        slots.forEach(slot => {
            const assignedResId = assignments[slot.slotId];
            if (!assignedResId) {
                totalPenalty += 5000; // Large penalty for unassigned shift slot
                return;
            }

            const resSched = schedule[assignedResId];
            resSched.days.add(slot.dayOfWeek);
            
            resSched.hoursByDay[slot.dayOfWeek] = (resSched.hoursByDay[slot.dayOfWeek] || 0) + slot.durationHours;
            
            if (!resSched.shiftsByDay[slot.dayOfWeek]) {
                resSched.shiftsByDay[slot.dayOfWeek] = [];
            }
            resSched.shiftsByDay[slot.dayOfWeek].push(slot.shiftName);
        });

        // Validate constraints per resource
        resources.forEach(r => {
            const resSched = schedule[r.id];
            const weeklyDays = resSched.days.size;

            // 1. Absent Day Check
            r.absentDays.forEach(day => {
                if (resSched.days.has(day)) {
                    totalPenalty += 1000;
                    violationMessages.push(`${r.name} (${r.id}) assigned on absent day (${day}).`);
                }
            });

            // 2. Daily Hours check
            for (const [day, hours] of Object.entries(resSched.hoursByDay)) {
                if (hours > r.maxDaily) {
                    totalPenalty += 500 + (hours - r.maxDaily) * 100;
                    violationMessages.push(`${r.name} (${r.id}) exceeds max daily hours on ${day} (${hours}h > ${r.maxDaily}h).`);
                }
                if (hours < r.minDaily) {
                    totalPenalty += 100 + (r.minDaily - hours) * 50;
                    violationMessages.push(`${r.name} (${r.id}) falls short of min daily hours on ${day} (${hours}h < ${r.minDaily}h).`);
                }
                
                // Double shift check on same day
                const shiftCount = resSched.shiftsByDay[day].length;
                if (shiftCount > 1) {
                    totalPenalty += 800;
                    violationMessages.push(`${r.name} (${r.id}) scheduled for multiple shifts (${resSched.shiftsByDay[day].join(' & ')}) on ${day}.`);
                }
            }

            // 3. Weekly Days check (only check if resource worked at all to avoid penalizing completely inactive resources unless minDays > 0)
            if (weeklyDays > 0 || r.minDays > 0) {
                if (weeklyDays > r.maxDays) {
                    totalPenalty += 300 + (weeklyDays - r.maxDays) * 150;
                    violationMessages.push(`${r.name} (${r.id}) scheduled for too many days (${weeklyDays} days > max ${r.maxDays} days).`);
                }
                if (weeklyDays < r.minDays) {
                    totalPenalty += 200 + (r.minDays - weeklyDays) * 100;
                    violationMessages.push(`${r.name} (${r.id}) scheduled for too few days (${weeklyDays} days < min ${r.minDays} days).`);
                }
            }
        });

        return {
            totalPenalty,
            violationMessages
        };
    }
});
