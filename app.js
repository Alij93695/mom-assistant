// ==========================================
// STATE MANAGEMENT & LOCAL STORAGE
// ==========================================
let state = {
    currentTab: 'dashboard',
    theme: 'dark',
    apiKey: localStorage.getItem('teams_mom_apikey') || '',
    customPrompt: localStorage.getItem('teams_mom_prompt') || '',
    username: localStorage.getItem('teams_mom_username') || 'Alex Smith',
    defaultAttendees: localStorage.getItem('teams_mom_attendees') || 'Sarah Connor, John Doe, Alex Smith',
    meetings: JSON.parse(localStorage.getItem('teams_mom_meetings')) || [],
    currentMeeting: {
        id: '',
        title: 'Project Sync & Alignment',
        date: new Date().toISOString().split('T')[0],
        attendees: 'Sarah Connor, John Doe, Alex Smith',
        notes: '',
        mom: null // stores { markdown: '', html: '', summary: '', actionItems: [], decisions: [] }
    }
};

// ==========================================
// SPEECH RECOGNITION (WEB SPEECH API)
// ==========================================
let recognition = null;
let isRecording = false;

if ('SpeechRecognition' in window || 'webkitSpeechRecognition' in window) {
    const SpeechRecognition = window.SpeechRecognition || window.webkitSpeechRecognition;
    recognition = new SpeechRecognition();
    recognition.continuous = true;
    recognition.interimResults = true;
    recognition.lang = 'en-US';

    recognition.onresult = (event) => {
        let interimTranscript = '';
        let finalTranscript = '';

        for (let i = event.resultIndex; i < event.results.length; ++i) {
            if (event.results[i].isFinal) {
                finalTranscript += event.results[i][0].transcript;
            } else {
                interimTranscript += event.results[i][0].transcript;
            }
        }

        if (finalTranscript) {
            appendTranscriptToFeed(finalTranscript);
            appendTranscriptToNotes(finalTranscript);
        }
    };

    recognition.onerror = (event) => {
        console.error('Speech Recognition Error:', event.error);
        if (event.error === 'not-allowed' || event.error === 'audio-capture') {
            stopDictationState();
            alert("Microphone access denied or not found. Please allow microphone permissions in your browser.");
        }
        // We ignore 'no-speech' so that onend can restart it seamlessly.
    };

    recognition.onend = () => {
        if (isRecording) {
            recognition.start(); // Auto-restart if we didn't explicitly stop it
        }
    };
}

// ==========================================
// MOCK DATA TEMPLATES FOR TESTRUNS
// ==========================================
const sampleMeetings = {
    standup: {
        title: 'Daily Scrum Standup',
        attendees: 'Alex Smith, Sarah Connor, John Doe, Marcus Wright',
        notes: `# Updates
- Alex: Finished building the API authentication endpoints. Working on unit tests today.
- Sarah: Designed the new layout for the MS Teams client extension. Looking for feedback on color palettes.
- John: Blocker on database schema migrations. Need to sync with Marcus later.
- Marcus: Reviewing server logs. CPU usage spiked to 85% yesterday. Investigating memory leaks.

# Decisions
- Decision: Migrate database tables after-hours at 10 PM.
- Decision: Sarah to use the Teams brand purple (#5B5FC7) as primary color for the UI.

# Actions
- Action: John to schedule a 15-min sync with Marcus regarding migration blockers by 2 PM.
- Action: Alex to push code commits for authentication to dev branch by end of day.
- Action: Marcus to scale server memory resources temporarily today.`
    },
    roadmap: {
        title: 'Q3 Product Roadmap Sync',
        attendees: 'Sarah Connor, John Doe, Alex Smith, Elena Gilbert',
        notes: `# Key Discussions
- Elena presented the roadmap goals. Focus on enhancing security compliance (ISO 27001) and refining the user search.
- We analyzed search latency. Currently takes 1.2s per query. Goal is < 300ms.
- Sarah highlighted resource constraints. Development team is fully loaded. We need to deprioritize minor dashboard enhancements.

# Decisions
- Decision: Postpone Dashboard widget customizations to Q4 to prioritize Search Performance.
- Decision: Allocate budget for hiring 2 contract developers next month.

# Actions
- Action: Elena to draft ISO 27001 readiness plan by June 15.
- Action: John to analyze current search queries and identify indexing bottlenecks by June 8.
- Action: Alex to prepare job description for contract developer positions by end of week.`
    },
    feedback: {
        title: 'Client Design Review',
        attendees: 'Alex Smith, Sarah Connor, Client Representative (Mr. Wayne)',
        notes: `# Notes
- Reviewing mockup drafts for the financial portfolio portal.
- Client likes the modern dark mode design and card layouts.
- Client feedback: The font size on performance graphs is too small to read on standard monitors.
- Client feedback: Need to see export buttons for CSV and PDF on every chart.
- Discussed delivery deadline. First staging release scheduled for next month.

# Decisions
- Decision: Increase graphic chart fonts to minimum 12px.
- Decision: Add quick export utility options to all data charts.

# Actions
- Action: Sarah to update dashboard design mockups with client adjustments by Wednesday.
- Action: Alex to implement CSV exporter libraries on the server-side by Friday.`
    }
};

// ==========================================
// TEAMS INITIALIZATION
// ==========================================
document.addEventListener('DOMContentLoaded', () => {
    // Check if loaded in Microsoft Teams
    if (typeof microsoftTeams !== 'undefined') {
        microsoftTeams.app.initialize().then(() => {
            console.log('Microsoft Teams SDK initialized successfully.');
            // Detect Teams theme if available
            microsoftTeams.app.getContext().then((context) => {
                if (context.app.theme) {
                    setTheme(context.app.theme);
                }
                if (context.user && context.user.userPrincipalName) {
                    document.getElementById('teams-username').innerText = context.user.displayName || context.user.userPrincipalName;
                }
            });
        }).catch((err) => {
            console.warn('Teams SDK failed to initialize. Running in standalone browser.', err);
        });
    }

    // Populate default date
    document.getElementById('meeting-date').value = state.currentMeeting.date;
    
    // Load config values into inputs
    document.getElementById('api-key-input').value = state.apiKey;
    if (state.customPrompt) {
        document.getElementById('ai-prompt-input').value = state.customPrompt;
    }
    document.getElementById('username-input').value = state.username;
    document.getElementById('teams-username').innerText = state.username;
    document.getElementById('default-attendees-input').value = state.defaultAttendees;
    document.getElementById('meeting-attendees').value = state.defaultAttendees;

    // Load recent meetings & actions
    renderDashboardLists();
    
    // Auto-update character count
    const textarea = document.getElementById('live-notes-area');
    textarea.addEventListener('input', () => {
        document.getElementById('notes-char-count').innerText = `${textarea.value.length} characters`;
    });
});

// ==========================================
// VIEW ROUTING & TAB NAVIGATION
// ==========================================
function switchTab(tabId) {
    state.currentTab = tabId;
    
    // Update navigation UI
    document.querySelectorAll('.nav-item').forEach(item => item.classList.remove('active'));
    document.getElementById(`nav-${tabId}`).classList.add('active');
    
    // Update header title
    const titleMap = {
        'dashboard': 'Dashboard',
        'editor': 'Live Note-Taker Workspace',
        'mom': 'M.O.M. Hub & Output',
        'settings': 'Settings & Integration'
    };
    document.getElementById('view-title').innerText = titleMap[tabId];
    
    // Show correct section view
    document.querySelectorAll('.tab-view').forEach(view => view.classList.remove('active'));
    document.getElementById(`view-${tabId}`).classList.add('active');

    // Trigger lists refresh on dashboard return
    if (tabId === 'dashboard') {
        renderDashboardLists();
    }
}

// ==========================================
// ACTIVE DICTATION CONTROLLER
// ==========================================
function toggleDictation() {
    if (!recognition) {
        alert('Web Speech Recognition API is not supported in this browser. Please try using Google Chrome or Microsoft Edge.');
        return;
    }

    const dictBtn = document.getElementById('dictation-btn');
    const statusText = document.getElementById('dictation-status');
    const rightPanel = document.querySelector('.editor-right');

    if (!isRecording) {
        // Start recording
        try {
            recognition.start();
            isRecording = true;
            dictBtn.classList.add('recording');
            statusText.innerText = 'Stop Dictation';
            rightPanel.classList.add('recording-active');
            
            // Auto switch info panel to transcription feed
            toggleRightPanelTab('dictation-feed');

            // Clear dummy text in listening feed if default
            const feed = document.getElementById('transcript-feed-box');
            if (feed.querySelector('.placeholder-text')) {
                feed.innerHTML = '';
            }
        } catch (e) {
            console.error('Failed to start dictation:', e);
        }
    } else {
        // Stop recording
        stopDictationState();
    }
}

function stopDictationState() {
    isRecording = false;
    const dictBtn = document.getElementById('dictation-btn');
    const statusText = document.getElementById('dictation-status');
    const rightPanel = document.querySelector('.editor-right');

    if (recognition) {
        recognition.stop();
    }
    
    dictBtn.classList.remove('recording');
    statusText.innerText = 'Start Dictation';
    rightPanel.classList.remove('recording-active');
}

function appendTranscriptToFeed(text) {
    const feed = document.getElementById('transcript-feed-box');
    const msg = document.createElement('div');
    msg.className = 'transcript-msg';
    
    const time = new Date().toLocaleTimeString([], { hour: '2-digit', minute: '2-digit', second: '2-digit' });
    msg.innerHTML = `<strong>[${time}]</strong> ${text}`;
    
    feed.appendChild(msg);
    feed.scrollTop = feed.scrollHeight;
}

function appendTranscriptToNotes(text) {
    const notesArea = document.getElementById('live-notes-area');
    const caretPos = notesArea.selectionStart;
    const currentText = notesArea.value;
    
    // Append at cursor or end of text
    const spacer = currentText.length > 0 && !currentText.endsWith('\n') ? ' ' : '';
    const updatedText = currentText.substring(0, caretPos) + spacer + text.trim() + '\n' + currentText.substring(notesArea.selectionEnd);
    
    notesArea.value = updatedText;
    notesArea.selectionStart = notesArea.selectionEnd = caretPos + spacer.length + text.trim().length + 1;
    document.getElementById('notes-char-count').innerText = `${notesArea.value.length} characters`;
}

function clearTranscriptFeed() {
    document.getElementById('transcript-feed-box').innerHTML = `
        <p class="placeholder-text">Listening feed cleared. Speak after starting dictation.</p>
    `;
}

function toggleRightPanelTab(tab) {
    document.querySelectorAll('.info-tab-btn').forEach(btn => btn.classList.remove('active'));
    document.getElementById(`tab-${tab}`).classList.add('active');

    document.querySelectorAll('.panel-section').forEach(sec => sec.classList.remove('active'));
    document.getElementById(`panel-${tab}`).classList.add('active');
}

// ==========================================
// EDITOR UTILITIES
// ==========================================
function insertNoteFormat(char) {
    const notesArea = document.getElementById('live-notes-area');
    const start = notesArea.selectionStart;
    const end = notesArea.selectionEnd;
    const text = notesArea.value;
    
    let insertion = char;
    if (start !== end) {
        const selection = text.substring(start, end);
        if (char === '**') {
            insertion = `**${selection}**`;
        } else {
            insertion = char + selection;
        }
    }
    
    notesArea.value = text.substring(0, start) + insertion + text.substring(end);
    notesArea.focus();
    notesArea.selectionStart = notesArea.selectionEnd = start + insertion.length;
}

function clearNotes() {
    if (confirm('Are you sure you want to clear all your current notes?')) {
        document.getElementById('live-notes-area').value = '';
        document.getElementById('notes-char-count').innerText = '0 characters';
    }
}

function loadSampleMeeting(key) {
    const m = sampleMeetings[key];
    if (m) {
        document.getElementById('meeting-title').value = m.title;
        document.getElementById('meeting-attendees').value = m.attendees;
        document.getElementById('live-notes-area').value = m.notes;
        document.getElementById('notes-char-count').innerText = `${m.notes.length} characters`;
        
        // Show notification toast
        showToast('Sample data loaded! Click Generate M.O.M. to process.');
    }
}

// ==========================================
// LOCAL / CLOUD M.O.M. GENERATOR ENGINE
// ==========================================
async function generateMOM() {
    const title = document.getElementById('meeting-title').value.trim() || 'Untitled Meeting';
    const date = document.getElementById('meeting-date').value;
    const attendees = document.getElementById('meeting-attendees').value.trim() || 'N/A';
    const notes = document.getElementById('live-notes-area').value.trim();

    if (!notes) {
        alert('Please write or record some notes first before generating a Minutes of Meeting (M.O.M.) report.');
        return;
    }

    // Stop recording if active
    if (isRecording) {
        stopDictationState();
    }

    // Capture state
    state.currentMeeting.title = title;
    state.currentMeeting.date = date;
    state.currentMeeting.attendees = attendees;
    state.currentMeeting.notes = notes;

    // Show Loader
    switchTab('mom');
    const loader = document.getElementById('mom-loader');
    const momGrid = document.getElementById('mom-main-grid');
    const progressFill = document.getElementById('mom-progress-fill');
    
    loader.classList.remove('hidden');
    momGrid.style.opacity = '0.1';
    momGrid.style.pointerEvents = 'none';

    // Simulate progress load
    let progress = 0;
    const interval = setInterval(() => {
        progress += 10;
        progressFill.style.width = `${progress}%`;
        if (progress >= 100) {
            clearInterval(interval);
        }
    }, 200);

    let momOutput = null;
    
    try {
        if (state.apiKey) {
            // Trigger actual Gemini API Call
            momOutput = await fetchGeminiMOM(title, date, attendees, notes);
        } else {
            // Trigger Smart Local NLP Rule-based Generator
            momOutput = generateLocalMOM(title, date, attendees, notes);
        }
        
        // Populate preview panel
        state.currentMeeting.mom = momOutput;
        displayMOM(momOutput);
        
    } catch (error) {
        console.error('Error generating M.O.M:', error);
        alert('Failed to generate M.O.M. Falling back to local generation. Check details in developer console.');
        // Fallback to local engine
        momOutput = generateLocalMOM(title, date, attendees, notes);
        state.currentMeeting.mom = momOutput;
        displayMOM(momOutput);
    } finally {
        clearInterval(interval);
        loader.classList.add('hidden');
        momGrid.style.opacity = '1';
        momGrid.style.pointerEvents = 'auto';
    }
}

// 1. Local NLP Rule-based Generator (Extremely fast, robust, client-side fallback)
function generateLocalMOM(title, date, attendees, notes) {
    const lines = notes.split('\n');
    let summaryText = `The team met on ${date} to discuss details regarding "${title}". Key updates were provided by attendees, and blockers/deadlines were assessed to align team priorities.`;
    
    let actionItems = [];
    let decisions = [];
    let discussions = {};
    let currentSection = 'General Notes';

    // Regex scanners for action items & decisions
    const actionRegex = /^(?:-|\*|\d+\.|\s)*action:\s*(.*)/i;
    const actionAssigneeRegex = /^(.*?)\s+to\s+(.*)/i;
    const todoRegex = /^(?:-|\*|\d+\.|\s)*todo:\s*(.*)/i;
    const decisionRegex = /^(?:-|\*|\d+\.|\s)*decision:\s*(.*)/i;
    const headerRegex = /^(?:#+\s*)(.*)/;

    lines.forEach(line => {
        const trimmed = line.trim();
        if (!trimmed) return;

        // Heading tracker
        const headerMatch = trimmed.match(headerRegex);
        if (headerMatch) {
            currentSection = headerMatch[1].trim();
            return;
        }

        // Action tracker
        const actionMatch = trimmed.match(actionRegex) || trimmed.match(todoRegex);
        if (actionMatch) {
            const rawAction = actionMatch[1].trim();
            let task = rawAction;
            let assignee = 'Unassigned';
            let priority = 'Medium';
            let dueDate = 'TBD';

            // Attempt assignee parser ("John to write tests")
            const assigneeMatch = rawAction.match(actionAssigneeRegex);
            if (assigneeMatch) {
                assignee = assigneeMatch[1].trim();
                task = assigneeMatch[2].trim();
            }

            // Attempt due-date parser ("by Friday" or "by June 10")
            const byMatch = task.match(/(.*)\s+by\s+(.*)/i);
            if (byMatch) {
                task = byMatch[1].trim();
                dueDate = byMatch[2].trim();
            }

            // High priority keyword filter
            if (task.toLowerCase().includes('urgent') || task.toLowerCase().includes('spiked') || task.toLowerCase().includes('blocker')) {
                priority = 'High';
            } else if (task.toLowerCase().includes('low') || task.toLowerCase().includes('eventually')) {
                priority = 'Low';
            }

            actionItems.push({ id: generateUID(), task, assignee, dueDate, priority, completed: false });
            return;
        }

        // Decision tracker
        const decisionMatch = trimmed.match(decisionRegex);
        if (decisionMatch) {
            decisions.push(decisionMatch[1].trim());
            return;
        }

        // Fallback discussion categorization
        if (!discussions[currentSection]) {
            discussions[currentSection] = [];
        }
        
        // Clean line markers
        const bulletText = trimmed.replace(/^[-*\d\.\s]+/, '');
        if (bulletText) {
            discussions[currentSection].push(bulletText);
        }
    });

    // Assemble default actions if none found
    if (actionItems.length === 0) {
        actionItems.push({ id: generateUID(), task: 'Review dashboard features & verify sync actions.', assignee: attendees.split(',')[0] || 'Organizer', dueDate: 'Next sync', priority: 'Medium', completed: false });
    }
    if (decisions.length === 0) {
        decisions.push('Maintain operational focus on sprint metrics and active items.');
    }

    // Compile Markdown output
    let md = `# Minutes of Meeting: ${title}\n\n`;
    md += `**Date:** ${date}  \n`;
    md += `**Attendees:** ${attendees}\n\n`;
    md += `## Executive Summary\n${summaryText}\n\n`;
    
    md += `## Key Decisions\n`;
    decisions.forEach(d => {
        md += `- [Decided] ${d}\n`;
    });
    md += `\n`;

    md += `## Action Items\n`;
    md += `| Done | Action Item | Assignee | Due Date | Priority |\n`;
    md += `| --- | --- | --- | --- | --- |\n`;
    actionItems.forEach(a => {
        md += `| [ ] | ${a.task} | **${a.assignee}** | *${a.dueDate}* | ${a.priority} |\n`;
    });
    md += `\n`;

    md += `## Discussion Details\n`;
    for (const [sec, items] of Object.entries(discussions)) {
        md += `### ${sec}\n`;
        items.forEach(it => {
            md += `- ${it}\n`;
        });
        md += `\n`;
    }

    // Compile HTML output
    let html = `<div class="mom-overview-section">`;
    html += `<p class="mom-executive-summary">${summaryText}</p>`;
    html += `</div>`;

    html += `<h3 class="mom-section-heading">Key Decisions</h3><ul>`;
    decisions.forEach(d => {
        html += `<li><i class="fa-solid fa-gavel text-purple" style="margin-right:8px; color:var(--teams-purple);"></i> ${d}</li>`;
    });
    html += `</ul>`;

    html += `<h3 class="mom-section-heading">Action Items Checklist</h3>`;
    html += `<div class="mom-table-container"><table class="mom-actions-table">`;
    html += `<thead><tr><th class="checkbox-cell">Done</th><th>Task Description</th><th>Assignee</th><th>Due Date</th><th>Priority</th></tr></thead><tbody>`;
    actionItems.forEach(a => {
        html += `<tr id="tr-${a.id}">`;
        html += `<td class="checkbox-cell"><input type="checkbox" class="action-checkbox" onchange="toggleActionItem('${a.id}')"></td>`;
        html += `<td>${a.task}</td>`;
        html += `<td><strong>${a.assignee}</strong></td>`;
        html += `<td><em>${a.dueDate}</em></td>`;
        html += `<td><span class="priority-badge ${a.priority.toLowerCase()}">${a.priority}</span></td>`;
        html += `</tr>`;
    });
    html += `</tbody></table></div>`;

    html += `<h3 class="mom-section-heading">Discussion Summary</h3>`;
    for (const [sec, items] of Object.entries(discussions)) {
        html += `<h4>${sec}</h4><ul>`;
        items.forEach(it => {
            html += `<li>${it}</li>`;
        });
        html += `</ul>`;
    }

    return {
        markdown: md,
        html: html,
        summary: summaryText,
        actionItems: actionItems,
        decisions: decisions
    };
}

// 2. Gemini Cloud API Fetch (Active LLM Integration)
async function fetchGeminiMOM(title, date, attendees, notes) {
    const systemPrompt = state.customPrompt || "Generate a complete and professional Minutes of Meeting (M.O.M) from the notes.";
    const userPrompt = `
Meeting Title: ${title}
Date: ${date}
Attendees: ${attendees}

Raw Notes/Transcript:
${notes}

Instructions:
1. Provide a beautiful Markdown format.
2. Structure: Executive Summary (3-4 sentences), a Markdown table of Action Items (with headers: Done, Action Item, Assignee, Due Date, Priority), and Key Decisions.
3. Keep it clear, concise, and professional.
`;

    const url = `https://generativelanguage.googleapis.com/v1beta/models/gemini-1.5-flash:generateContent?key=${state.apiKey}`;
    
    const response = await fetch(url, {
        method: 'POST',
        headers: {
            'Content-Type': 'application/json'
        },
        body: JSON.stringify({
            contents: [
                {
                    parts: [
                        {
                            text: systemPrompt + "\n" + userPrompt
                        }
                    ]
                }
            ]
        })
    });

    if (!response.ok) {
        const errorText = await response.text();
        throw new Error(`Gemini API request failed: ${response.status} - ${errorText}`);
    }

    const data = await response.json();
    const markdownOutput = data.candidates[0].content.parts[0].text;
    
    // Parse Gemini Markdown output into elements
    return parseGeminiMarkdown(markdownOutput, title, date, attendees);
}

// Helper to translate LLM raw markdown output into dynamic interactive HTML elements
function parseGeminiMarkdown(markdown, title, date, attendees) {
    // Simple converter that renders markdown block tags
    let html = markdown
        .replace(/^# (.*$)/gim, '<h2 class="mom-section-heading">$1</h2>')
        .replace(/^## (.*$)/gim, '<h3 class="mom-section-heading">$1</h3>')
        .replace(/^### (.*$)/gim, '<h4>$1</h4>')
        .replace(/\*\*(.*?)\*\*/g, '<strong>$1</strong>')
        .replace(/\*(.*?)\*/g, '<em>$1</em>')
        .replace(/`([^`]+)`/g, '<code>$1</code>');

    // Extract table structure and insert active interactive classes
    // We check for table rows: | [ ] | Task | Assignee | Due Date | Priority |
    let actionItems = [];
    const tableRegex = /\|?\s*(\[[\sxX]?\])\s*\|\s*([^|]+)\|\s*([^|]+)\|\s*([^|]+)\|\s*([^|\r\n]+)\|?/g;
    let tableMatch;
    
    // Find all action rows to record state
    const lines = markdown.split('\n');
    lines.forEach(line => {
        if (line.includes('|') && (line.includes('[ ]') || line.includes('[x]') || line.includes('[X]'))) {
            const cells = line.split('|').map(c => c.trim()).filter(c => c !== '');
            if (cells.length >= 4) {
                const isCompleted = cells[0].toLowerCase().includes('x');
                const task = cells[1].replace(/\[[\sxX]?\]/, '').trim();
                const assignee = cells[2].replace(/\*\*/g, '').trim();
                const dueDate = cells[3].replace(/\*/g, '').trim();
                const priorityRaw = cells[4] ? cells[4].trim() : 'Medium';
                
                actionItems.push({
                    id: generateUID(),
                    task,
                    assignee,
                    dueDate,
                    priority: priorityRaw,
                    completed: isCompleted
                });
            }
        }
    });

    // Reconstruct tables in HTML with standard CSS classes and toggles
    if (actionItems.length > 0) {
        let replacementTable = `<div class="mom-table-container"><table class="mom-actions-table">`;
        replacementTable += `<thead><tr><th class="checkbox-cell">Done</th><th>Task Description</th><th>Assignee</th><th>Due Date</th><th>Priority</th></tr></thead><tbody>`;
        actionItems.forEach(a => {
            replacementTable += `<tr id="tr-${a.id}" class="${a.completed ? 'action-row-completed' : ''}">`;
            replacementTable += `<td class="checkbox-cell"><input type="checkbox" class="action-checkbox" ${a.completed ? 'checked' : ''} onchange="toggleActionItem('${a.id}')"></td>`;
            replacementTable += `<td>${a.task}</td>`;
            replacementTable += `<td><strong>${a.assignee}</strong></td>`;
            replacementTable += `<td><em>${a.dueDate}</em></td>`;
            replacementTable += `<td><span class="priority-badge ${a.priority.toLowerCase().includes('high') ? 'high' : a.priority.toLowerCase().includes('low') ? 'low' : 'medium'}">${a.priority}</span></td>`;
            replacementTable += `</tr>`;
        });
        replacementTable += `</tbody></table></div>`;

        // Replace raw Markdown table block in the html content
        // Locate where table structure begins/ends in HTML string
        const tableBlockRegex = /\|[\s\-\|:]+\|[\s\S]*?(\|\s*\[[\sxX]?\][\s\S]*?)(?=\n\n|\n[a-zA-Z#]|$)/;
        html = html.replace(tableBlockRegex, replacementTable);
    }

    // Convert list bullets to standard tags if not done
    html = html.replace(/^\s*-\s*(.*)/gim, '<li>$1</li>');
    html = html.replace(/(<li>.*<\/li>)/g, '<ul>$1</ul>');
    html = html.replace(/<\/ul>\s*<ul>/g, ''); // merge adjacent lists

    return {
        markdown: markdown,
        html: html,
        summary: 'Generated dynamically via Gemini API.',
        actionItems: actionItems,
        decisions: []
    };
}

// ==========================================
// MOM ACTION LOGIC & STATE HANDLERS
// ==========================================
function displayMOM(momObj) {
    document.getElementById('preview-meeting-title').innerText = state.currentMeeting.title;
    document.getElementById('preview-meeting-date').innerText = formatDate(state.currentMeeting.date);
    document.getElementById('preview-meeting-attendees').innerText = state.currentMeeting.attendees;
    
    // Set formatted view HTML
    document.getElementById('mom-formatted-view').innerHTML = momObj.html;
    
    // Set raw markdown
    document.getElementById('mom-raw-markdown').value = momObj.markdown;
}

function toggleActionItem(actionId) {
    const row = document.getElementById(`tr-${actionId}`);
    if (row) {
        const checkbox = row.querySelector('.action-checkbox');
        if (checkbox.checked) {
            row.classList.add('action-row-completed');
        } else {
            row.classList.remove('action-row-completed');
        }
    }
}

function saveMeetingToHistory() {
    const m = state.currentMeeting;
    
    // Create new entry
    const savedMeeting = {
        id: generateUID(),
        title: m.title,
        date: m.date,
        attendees: m.attendees,
        notes: m.notes,
        mom: m.mom
    };

    // Add to history
    state.meetings.unshift(savedMeeting);
    localStorage.setItem('teams_mom_meetings', JSON.stringify(state.meetings));

    showToast('Meeting successfully saved to Dashboard history!');
    
    // Redirect to Dashboard
    setTimeout(() => {
        switchTab('dashboard');
    }, 1000);
}

// ==========================================
// EXPORTING AND COPY HUB LOGIC
// ==========================================
function copyToClipboard(format) {
    let textToCopy = '';
    const m = state.currentMeeting;

    if (!m.mom) {
        alert('No generated M.O.M. to copy.');
        return;
    }

    if (format === 'markdown') {
        textToCopy = m.mom.markdown;
    } else if (format === 'text') {
        // Strip markdown characters for a clean text representation
        textToCopy = m.mom.markdown
            .replace(/#+\s+/g, '')
            .replace(/\|/g, ' ')
            .replace(/\*/g, '')
            .replace(/\[\s\]/g, '☐')
            .replace(/\[x\]/gi, '☑');
    } else if (format === 'teams') {
        // Build customized MS Teams Message Layout using Emoji headings
        textToCopy = `📢 **Minutes of Meeting: ${m.title}**\n`;
        textToCopy += `📅 *Date:* ${formatDate(m.date)} | 👥 *Attendees:* ${m.attendees}\n\n`;
        textToCopy += `💡 **EXECUTIVE SUMMARY**\n${m.mom.summary || 'Summary is ready in the main notes panel.'}\n\n`;
        
        textToCopy += `🎯 **PENDING ACTION ITEMS**\n`;
        const activeActions = m.mom.actionItems.filter(a => !a.completed);
        if (activeActions.length > 0) {
            activeActions.forEach(a => {
                textToCopy += `▪️ **${a.assignee}**: ${a.task} *(Due: ${a.dueDate} | ${a.priority} Priority)*\n`;
            });
        } else {
            textToCopy += `▪️ No actions pending.\n`;
        }
        textToCopy += `\n`;
        
        textToCopy += `📌 **DECISIONS MADE**\n`;
        if (m.mom.decisions && m.mom.decisions.length > 0) {
            m.mom.decisions.forEach(d => {
                textToCopy += `▪️ ${d}\n`;
            });
        } else {
            textToCopy += `▪️ Decisions logged inside output markdown.\n`;
        }
    }

    // Write to clipboard
    navigator.clipboard.writeText(textToCopy).then(() => {
        showToast('Successfully copied M.O.M. to your clipboard!');
    }).catch(err => {
        console.error('Failed to copy text: ', err);
        // Fallback: select raw textarea contents
        const rawTextarea = document.getElementById('mom-raw-markdown');
        rawTextarea.select();
        document.execCommand('copy');
        showToast('Successfully copied M.O.M. to your clipboard!');
    });
}

function showToast(message) {
    const toast = document.getElementById('copy-toast');
    toast.innerHTML = `<i class="fa-solid fa-circle-check"></i> ${message}`;
    toast.classList.add('show');
    
    setTimeout(() => {
        toast.classList.remove('show');
    }, 3000);
}

// ==========================================
// DASHBOARD POPULATORS
// ==========================================
function renderDashboardLists() {
    const meetingsContainer = document.getElementById('meetings-list-container');
    const actionsContainer = document.getElementById('global-action-items-container');
    
    // Clear list wrappers
    meetingsContainer.innerHTML = '';
    actionsContainer.innerHTML = '';

    // If no meetings saved, show default guidance cards
    if (state.meetings.length === 0) {
        meetingsContainer.innerHTML = `
            <div style="text-align:center; padding:40px; color:var(--text-secondary);">
                <i class="fa-regular fa-folder-open" style="font-size:2.5rem; margin-bottom:12px; color:var(--text-muted);"></i>
                <p>No meeting logs found. Create your first live note session above to begin!</p>
            </div>
        `;
        actionsContainer.innerHTML = `
            <div style="text-align:center; padding:40px; color:var(--text-secondary);">
                <i class="fa-regular fa-circle-check" style="font-size:2.5rem; margin-bottom:12px; color:var(--text-muted);"></i>
                <p>All action items completed or no meetings saved.</p>
            </div>
        `;
        
        document.getElementById('stat-meetings-count').innerText = '0';
        document.getElementById('stat-actions-count').innerText = '0';
        return;
    }

    // Update statistical counters
    document.getElementById('stat-meetings-count').innerText = state.meetings.length;
    
    let totalActions = 0;
    state.meetings.forEach(m => {
        if (m.mom && m.mom.actionItems) {
            totalActions += m.mom.actionItems.length;
        }
    });
    document.getElementById('stat-actions-count').innerText = totalActions;

    // Render meetings list
    state.meetings.forEach(m => {
        const item = document.createElement('div');
        item.className = 'meeting-item-row';
        item.onclick = () => {
            state.currentMeeting = m;
            displayMOM(m.mom);
            switchTab('mom');
        };

        item.innerHTML = `
            <div class="meeting-item-info">
                <h4>${m.title}</h4>
                <div class="meeting-item-meta">
                    <span><i class="fa-regular fa-calendar"></i> ${formatDate(m.date)}</span>
                    <span><i class="fa-regular fa-user"></i> ${m.attendees.split(',').length} attendees</span>
                </div>
            </div>
            <button class="btn-subtle" onclick="deleteMeeting('${m.id}', event)"><i class="fa-solid fa-trash-can"></i></button>
        `;
        meetingsContainer.appendChild(item);
    });

    // Render global actions list
    let pendingActions = [];
    state.meetings.forEach(m => {
        if (m.mom && m.mom.actionItems) {
            m.mom.actionItems.forEach(action => {
                if (!action.completed) {
                    pendingActions.push({
                        meetingTitle: m.title,
                        ...action
                    });
                }
            });
        }
    });

    if (pendingActions.length === 0) {
        actionsContainer.innerHTML = `
            <div style="text-align:center; padding:40px; color:var(--text-secondary);">
                <i class="fa-regular fa-circle-check" style="font-size:2.5rem; margin-bottom:12px; color:var(--text-muted);"></i>
                <p>All items checked off!</p>
            </div>
        `;
    } else {
        pendingActions.slice(0, 5).forEach(act => {
            const card = document.createElement('div');
            card.className = 'action-item-card';
            card.innerHTML = `
                <div class="action-item-desc">${act.task}</div>
                <div class="action-item-footer">
                    <span>Assigned: <strong>${act.assignee}</strong> (Due ${act.dueDate})</span>
                    <span class="priority-badge ${act.priority.toLowerCase()}">${act.priority}</span>
                </div>
            `;
            actionsContainer.appendChild(card);
        });
    }
}

function deleteMeeting(id, event) {
    event.stopPropagation(); // Avoid triggering row selection click
    
    if (confirm('Are you sure you want to delete this meeting log from history?')) {
        state.meetings = state.meetings.filter(m => m.id !== id);
        localStorage.setItem('teams_mom_meetings', JSON.stringify(state.meetings));
        renderDashboardLists();
        showToast('Meeting deleted.');
    }
}

function searchMeetings() {
    const query = document.getElementById('search-input').value.toLowerCase();
    const rows = document.querySelectorAll('.meeting-item-row');
    
    rows.forEach(row => {
        const title = row.querySelector('h4').innerText.toLowerCase();
        if (title.includes(query)) {
            row.style.display = 'flex';
        } else {
            row.style.display = 'none';
        }
    });
}

// ==========================================
// CONFIGURATION & SETTINGS LOGIC
// ==========================================
function toggleApiKeyVisibility() {
    const input = document.getElementById('api-key-input');
    const btn = document.getElementById('api-key-toggle');
    if (input.type === 'password') {
        input.type = 'text';
        btn.innerHTML = `<i class="fa-solid fa-eye-slash"></i>`;
    } else {
        input.type = 'password';
        btn.innerHTML = `<i class="fa-solid fa-eye"></i>`;
    }
}

// Save inputs on change
document.getElementById('api-key-input').addEventListener('change', (e) => {
    state.apiKey = e.target.value.trim();
    localStorage.setItem('teams_mom_apikey', state.apiKey);
});

document.getElementById('ai-prompt-input').addEventListener('change', (e) => {
    state.customPrompt = e.target.value.trim();
    localStorage.setItem('teams_mom_prompt', state.customPrompt);
});

document.getElementById('default-attendees-input').addEventListener('change', (e) => {
    state.defaultAttendees = e.target.value.trim();
    localStorage.setItem('teams_mom_attendees', state.defaultAttendees);
    document.getElementById('meeting-attendees').value = state.defaultAttendees;
});

function updateProfileName(val) {
    state.username = val;
    localStorage.setItem('teams_mom_username', val);
    document.getElementById('teams-username').innerText = val;
    
    // Update avatar initials
    const initials = val.split(' ').map(n => n[0]).join('').toUpperCase().substring(0, 2);
    document.getElementById('user-avatar').innerText = initials || 'AI';
}

// ==========================================
// THEMING HANDLERS
// ==========================================
function toggleTheme() {
    const newTheme = state.theme === 'dark' ? 'light' : 'dark';
    setTheme(newTheme);
}

function setTheme(theme) {
    state.theme = theme;
    const body = document.body;
    const themeBtn = document.getElementById('theme-toggle-btn');
    
    if (theme === 'dark') {
        body.classList.remove('teams-light-theme');
        body.classList.add('teams-dark-theme');
        themeBtn.innerHTML = `<i class="fa-solid fa-moon"></i>`;
    } else {
        body.classList.remove('teams-dark-theme');
        body.classList.add('teams-light-theme');
        themeBtn.innerHTML = `<i class="fa-solid fa-sun"></i>`;
    }
}

// ==========================================
// TEAMS MANIFEST DOWNLOAD UTILITY
// ==========================================
function downloadManifest() {
    const manifest = {
        "$schema": "https://developer.microsoft.com/en-us/json-schemas/teams/v1.15/MicrosoftTeams.schema.json",
        "manifestVersion": "1.15",
        "version": "1.0.0",
        "id": "c88f114e-6e21-4f92-9cb7-740b2a3fa41f",
        "packageName": "com.teams.notes.mom",
        "developer": {
            "name": "AI Notes Workspace Developer",
            "websiteUrl": "https://localhost:8080",
            "privacyUrl": "https://localhost:8080/privacy",
            "termsOfUseUrl": "https://localhost:8080/terms"
        },
        "icons": {
            "color": "color.png",
            "outline": "outline.png"
        },
        "name": {
            "short": "AI Note Taker & M.O.M. Extension",
            "full": "AI Note Taker & M.O.M. Creator Extension for Teams"
        },
        "description": {
            "short": "Live note-taking, voice dictation, and instant AI M.O.M. creation.",
            "full": "Add a dedicated tab in MS Teams to capture meetings via voice dictation or active live typing, automatically summarize content with AI, outline key decisions, draft Action Items, and copy results directly."
        },
        "configurableTabs": [],
        "staticTabs": [
            {
                "entityId": "aiNotesTab",
                "name": "AI M.O.M. Notes",
                "contentUrl": window.location.href || "https://localhost:8080/index.html",
                "websiteUrl": window.location.href || "https://localhost:8080/index.html",
                "scopes": [
                    "personal"
                ]
            }
        ],
        "permissions": [
            "identity",
            "messageBackingStore"
        ],
        "validDomains": [
            window.location.hostname || "localhost"
        ]
    };

    const dataStr = "data:text/json;charset=utf-8," + encodeURIComponent(JSON.stringify(manifest, null, 2));
    const dlAnchorElem = document.createElement('a');
    dlAnchorElem.setAttribute("href", dataStr);
    dlAnchorElem.setAttribute("download", "manifest.json");
    dlAnchorElem.click();
}

// ==========================================
// AUXILIARY UTILITY FUNCTIONS
// ==========================================
function generateUID() {
    return 'uid-' + Math.random().toString(36).substr(2, 9);
}

function formatDate(dateStr) {
    if (!dateStr) return '';
    const options = { year: 'numeric', month: 'short', day: 'numeric' };
    return new Date(dateStr).toLocaleDateString(undefined, options);
}
