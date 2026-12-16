window.isDarkMode = false;

try {window.isDarkMode = localStorage.getItem("hakoTheme") === "dark"} catch (e) {}

function applyDarkMode(isDark, rerenderCharts = true) {
    window.isDarkMode   = isDark;
    const darkBtn       = document.getElementById('darkModeToggleBtn');

    if (window.isDarkMode) {
        document.body.classList.add('dark-mode');

        if (darkBtn) {
            darkBtn.innerText               = '⏾';
            darkBtn.style.backgroundColor   = 'white';
            darkBtn.style.color             = '#323232';
        }
    }

    else {
        document.body.classList.remove('dark-mode');

        if (darkBtn) {
            darkBtn.innerText               = '⦿';
            darkBtn.style.backgroundColor   = 'black';
            darkBtn.style.color             = 'white';
        }
    }

    if (rerenderCharts) {
        if (typeof renderTierCharts         === 'function') renderTierCharts        ();
        if (typeof renderSongHeatmap        === 'function') renderSongHeatmap       ();
        if (typeof renderGuessScatterChart  === 'function') renderGuessScatterChart ();
        if (typeof renderListChart          === 'function') renderListChart         ();

        window.dispatchEvent(new Event('resize'));
    }
}

applyDarkMode(window.isDarkMode, false);

window.toggleDarkMode = function() {
    const nextDark = !window.isDarkMode;
    try {localStorage.setItem("hakoTheme", nextDark ? "dark" : "light")} catch (e) {}
    applyDarkMode(nextDark, true);
};

const tabContainer  = document.getElementById('tabContainer');
const tourTabBtn    = document.getElementById('tourTabBtn');
const helpAnchor    = document.getElementById('globalHelpWrapper');

if (use_teams)  tourTabBtn.innerText = "Tour/Team";
else            tourTabBtn.innerText = "Tour";

if (use_teams)  helpAnchor.insertAdjacentHTML('beforebegin', `<button class="tab-btn desktop-tab-btn" onclick="switchDashboardTab(event, 'tier-tab')">Tier</button>`);
                helpAnchor.insertAdjacentHTML('beforebegin', `<button class="tab-btn desktop-tab-btn" onclick="switchDashboardTab(event, 'song-tab')">Song</button>`);
if (watched)    helpAnchor.insertAdjacentHTML('beforebegin', `<button class="tab-btn desktop-tab-btn" onclick="switchDashboardTab(event, 'guess-tab')">Guess/List</button>`);
else            helpAnchor.insertAdjacentHTML('beforebegin', `<button class="tab-btn desktop-tab-btn" onclick="switchDashboardTab(event, 'guess-tab')">Guess</button>`);
                helpAnchor.insertAdjacentHTML('beforebegin', `<button class="tab-btn desktop-tab-btn" onclick="switchDashboardTab(event, 'search-tab')">Search</button>`);
                helpAnchor.insertAdjacentHTML('beforebegin', `<button class="tab-btn desktop-tab-btn" onclick="switchDashboardTab(event, 'quiz-tab')">Quiz</button>`);

function getDesktopTabButtons() {return Array.from(document.querySelectorAll('.desktop-tab-btn')).map(btn => {
    const onclickAttr   = btn.getAttribute('onclick') || '';
    const match         = onclickAttr.match(/'([^']+)'/);

    return {btn, tabId: match ? match[1] : '', label: btn.innerText.trim()};
}).filter(item => item.tabId)}

function updateMobileTabDropdown(activeTabId) {
    const toggleBtn = document.getElementById('mobileTabDropdownToggle');
    const dropdown  = document.getElementById('mobileTabDropdown');

    if (!toggleBtn || !dropdown) return;

    const tabs          = getDesktopTabButtons();
    const activeTab     = tabs.find(t => t.tabId === activeTabId) || tabs[0];
    const sizers        = tabs.map(t => `<span class="mobile-tab-sizer" aria-hidden="true">${t.label} <span class="text-[11px] align-middle">▼</span></span>`).join('');
    toggleBtn.innerHTML = `${sizers}<span><span id="mobileActiveTabLabel">${activeTab ? activeTab.label : ''}</span> <span class="text-[11px] align-middle">▼</span></span>`;

    dropdown.innerHTML = tabs
        .filter (t => t.tabId !== activeTabId)
        .map    (t => `<button class="w-full px-3 py-1.5 border-b last:border-0 block text-center font-bold whitespace-nowrap cursor-pointer transition-colors" onclick="selectMobileTab(event, '${t.tabId}')">${t.label}</button>`)
        .join   ('');
}

window.toggleMobileTabDropdown = function(event) {
    event.stopPropagation();
    const dropdown = document.getElementById('mobileTabDropdown');

    if (dropdown) {
        dropdown.classList.toggle('hidden');
        dropdown.classList.toggle('flex', !dropdown.classList.contains('hidden'));
    }

    const archiveMenu = document.getElementById('archiveDropdown');
    if (archiveMenu) archiveMenu.classList.add('hidden');

    closeAllRoundDropdowns();
    document.querySelectorAll('#globalGearWrapper > div, #globalHelpWrapper > div').forEach(el => {if (el.id.includes('Dropdown')) el.classList.add('hidden')});
};

window.selectMobileTab = function(event, tabId) {
    event.stopPropagation();

    const match = getDesktopTabButtons().find(t => t.tabId === tabId);
    switchDashboardTab(match ? {currentTarget: match.btn} : null, tabId);

    const dropdown = document.getElementById('mobileTabDropdown');

    if (dropdown) {
        dropdown.classList.add      ('hidden');
        dropdown.classList.remove   ('flex');
    }
};

updateMobileTabDropdown('player-tab');

function switchDashboardTab(evt, tabId) {
    if (tabId !== 'quiz-tab' && typeof exitQuizEngine === 'function') exitQuizEngine();

    document.querySelectorAll('.tab-content')       .forEach(el => el.classList.remove('active-content'));
    document.querySelectorAll('.desktop-tab-btn')   .forEach(el => el.classList.remove('active-tab'));

    const targetTab = document.getElementById(tabId);
    if (targetTab) targetTab.classList.add('active-content');

    if (evt && evt.currentTarget && evt.currentTarget.classList.contains('desktop-tab-btn')) evt.currentTarget.classList.add('active-tab');
    else {
        const match = getDesktopTabButtons().find(t => t.tabId === tabId);
        if (match) match.btn.classList.add('active-tab');
    }

    updateMobileTabDropdown(tabId);
    const mobileDrop = document.getElementById('mobileTabDropdown');

    if (mobileDrop) {
        mobileDrop.classList.add    ('hidden');
        mobileDrop.classList.remove ('flex');
    }

    window.dispatchEvent(new Event('resize'));

    const gearWrapper = document.getElementById('globalGearWrapper');
    const helpWrapper = document.getElementById('globalHelpWrapper');

    if (gearWrapper) {
        if (['player-tab', 'tier-tab', 'search-tab', 'quiz-tab'].includes(tabId) || (tabId === 'guess-tab' && watched)) gearWrapper.classList.remove    ('invisible');
        else                                                                                                            gearWrapper.classList.add       ('invisible');
    }

    if (helpWrapper) {
        if (['player-tab', 'tier-tab', 'guess-tab', 'search-tab', 'song-tab', 'quiz-tab'].includes(tabId))  helpWrapper.classList.remove    ('invisible');
        else                                                                                                helpWrapper.classList.add       ('invisible');
    }

    if (tabId !== 'quiz-tab') {
        const pauseBtn  = document.getElementById("globalQuizPauseBtn");
        const returnBtn = document.getElementById("globalQuizReturnBtn");

        if (pauseBtn)   pauseBtn    .classList.add("hidden");
        if (returnBtn)  returnBtn   .classList.add("hidden");
    }

    document.querySelectorAll('#globalGearWrapper > div, #globalHelpWrapper > div').forEach(el => {
        if (el.id.includes('Dropdown')) el.classList.add('hidden');
    });
}

window.toggleGlobalGear = function(event) {
    event.stopPropagation();
    const mobileTabDrop = document.getElementById("mobileTabDropdown");

    if (mobileTabDrop) {
        mobileTabDrop.classList.add     ("hidden");
        mobileTabDrop.classList.remove  ("flex");
    }

    const activeTab = document.querySelector('.tab-content.active-content').id;

    if (activeTab === 'player-tab') {
        document.getElementById("playerColumnSettingsDropdown") .classList.toggle   ("hidden");
        document.getElementById("columnSettingsDropdown")       .classList.add      ("hidden");
        document.getElementById("tierSettingsDropdown")         .classList.add      ("hidden");
        document.getElementById("guessSettingsDropdown")        .classList.add      ("hidden");
        document.getElementById("quizSettingsDropdown")         .classList.add      ("hidden");
    }

    else if (activeTab === 'tier-tab') {
        document.getElementById("tierSettingsDropdown")         .classList.toggle   ("hidden");
        document.getElementById("playerColumnSettingsDropdown") .classList.add      ("hidden");
        document.getElementById("columnSettingsDropdown")       .classList.add      ("hidden");
        document.getElementById("guessSettingsDropdown")        .classList.add      ("hidden");
        document.getElementById("quizSettingsDropdown")         .classList.add      ("hidden");
    }

    else if (activeTab === 'search-tab') {
        document.getElementById("columnSettingsDropdown")       .classList.toggle   ("hidden");
        document.getElementById("playerColumnSettingsDropdown") .classList.add      ("hidden");
        document.getElementById("tierSettingsDropdown")         .classList.add      ("hidden");
        document.getElementById("guessSettingsDropdown")        .classList.add      ("hidden");
        document.getElementById("quizSettingsDropdown")         .classList.add      ("hidden");
    }

    else if (activeTab === 'guess-tab' && watched) {
        document.getElementById("guessSettingsDropdown")        .classList.toggle   ("hidden");
        document.getElementById("playerColumnSettingsDropdown") .classList.add      ("hidden");
        document.getElementById("columnSettingsDropdown")       .classList.add      ("hidden");
        document.getElementById("tierSettingsDropdown")         .classList.add      ("hidden");
        document.getElementById("quizSettingsDropdown")         .classList.add      ("hidden");
    }

    else if (activeTab === 'quiz-tab') {
        document.getElementById("quizSettingsDropdown")         .classList.toggle("hidden");
        document.getElementById("playerColumnSettingsDropdown") .classList.add("hidden");
        document.getElementById("columnSettingsDropdown")       .classList.add("hidden");
        document.getElementById("tierSettingsDropdown")         .classList.add("hidden");
        document.getElementById("guessSettingsDropdown")        .classList.add("hidden");
    }
};

window.toggleGlobalHelp = function(event) {
    event.stopPropagation();
    const mobileTabDrop = document.getElementById("mobileTabDropdown");

    if (mobileTabDrop) {
        mobileTabDrop.classList.add     ("hidden");
        mobileTabDrop.classList.remove  ("flex");
    }

    const activeTab = document.querySelector('.tab-content.active-content').id;

    if (activeTab === 'player-tab') {
        document.getElementById("playerGuideDropdown")  .classList.toggle   ("hidden");
        document.getElementById("tierGuideDropdown")    .classList.add      ("hidden");
        document.getElementById("guessGuideDropdown")   .classList.add      ("hidden");
        document.getElementById("songGuideDropdown")    .classList.add      ("hidden");
        document.getElementById("searchGuideDropdown")  .classList.add      ("hidden");
        document.getElementById("quizGuideDropdown")    .classList.add      ("hidden");
    }

    else if (activeTab === 'tier-tab') {
        document.getElementById("tierGuideDropdown")    .classList.toggle   ("hidden");
        document.getElementById("playerGuideDropdown")  .classList.add      ("hidden");
        document.getElementById("guessGuideDropdown")   .classList.add      ("hidden");
        document.getElementById("songGuideDropdown")    .classList.add      ("hidden");
        document.getElementById("searchGuideDropdown")  .classList.add      ("hidden");
        document.getElementById("quizGuideDropdown")    .classList.add      ("hidden");
    }

    else if (activeTab === 'guess-tab') {
        document.getElementById("guessGuideDropdown")   .classList.toggle   ("hidden");
        document.getElementById("playerGuideDropdown")  .classList.add      ("hidden");
        document.getElementById("tierGuideDropdown")    .classList.add      ("hidden");
        document.getElementById("songGuideDropdown")    .classList.add      ("hidden");
        document.getElementById("searchGuideDropdown")  .classList.add      ("hidden");
        document.getElementById("quizGuideDropdown")    .classList.add      ("hidden");
    }

    else if (activeTab === 'song-tab') {
        document.getElementById("songGuideDropdown")    .classList.toggle   ("hidden");
        document.getElementById("playerGuideDropdown")  .classList.add      ("hidden");
        document.getElementById("tierGuideDropdown")    .classList.add      ("hidden");
        document.getElementById("guessGuideDropdown")   .classList.add      ("hidden");
        document.getElementById("searchGuideDropdown")  .classList.add      ("hidden");
        document.getElementById("quizGuideDropdown")    .classList.add      ("hidden");
    }

    else if (activeTab === 'search-tab') {
        document.getElementById("searchGuideDropdown")  .classList.toggle   ("hidden");
        document.getElementById("playerGuideDropdown")  .classList.add      ("hidden");
        document.getElementById("tierGuideDropdown")    .classList.add      ("hidden");
        document.getElementById("songGuideDropdown")    .classList.add      ("hidden");
        document.getElementById("guessGuideDropdown")   .classList.add      ("hidden");
        document.getElementById("quizGuideDropdown")    .classList.add      ("hidden");
    }

    else if (activeTab === 'quiz-tab') {
        document.getElementById("quizGuideDropdown")    .classList.toggle   ("hidden");
        document.getElementById("playerGuideDropdown")  .classList.add      ("hidden");
        document.getElementById("tierGuideDropdown")    .classList.add      ("hidden");
        document.getElementById("guessGuideDropdown")   .classList.add      ("hidden");
        document.getElementById("songGuideDropdown")    .classList.add      ("hidden");
        document.getElementById("searchGuideDropdown")  .classList.add      ("hidden");
    }
};

window.toggleArchiveDropdown = function(event) {
    event.stopPropagation();

    document.getElementById("archiveDropdown").classList.toggle("hidden");
    closeAllRoundDropdowns();

    const mobileTabDrop = document.getElementById("mobileTabDropdown");

    if (mobileTabDrop) {
        mobileTabDrop.classList.add     ("hidden");
        mobileTabDrop.classList.remove  ("flex");
    }

    document.querySelectorAll('#globalGearWrapper > div, #globalHelpWrapper > div').forEach(el => {if (el.id.includes('Dropdown')) el.classList.add('hidden')});
};

async function populateArchiveDropdown() {
    const dropdown = document.getElementById("archiveDropdown");
    if (!dropdown) return;

    try {
        const response = await fetch("https://api.github.com/repos/frittutisna/Stats-Archive/contents");
        if (!response.ok) throw new Error("Failed to scan archive directory");

        const files             = await response.json();
        const timestampPattern  = /^\d{10}$/;
        const pastToursArchive  = files
            .filter(item => item.type === "dir" && timestampPattern.test(item.name))
            .map(item => {
                const name              = item.name;
                const formattedLabel    = `20${name.substring(0, 2)}/${name.substring(2, 4)}/${name.substring(4, 6)} ${name.substring(6, 8)}:${name.substring(8, 10)} JST`;

                return {id: name, label: formattedLabel};
            })
            .sort((a, b) => b.id.localeCompare(a.id));

        if (pastToursArchive.length === 0) {
            dropdown.innerHTML = `<p class="px-4 py-2 text-gray-500 italic text-center">No archives found</p>`;
            return;
        }

        dropdown.innerHTML = pastToursArchive.map(tour => `
            <a href="https://frittutisna.github.io/Stats-Archive/${tour.id}/index.html" 
               class="px-2 py-1 text-black border-b last:border-0 block text-center font-bold no-underline transition-colors">
               ${tour.label}
            </a>
        `).join('');
    }

    catch (err) {
        console.error("Failed to scan for Archive dropdown:", err);
        dropdown.innerHTML = `<p class="px-4 py-2 text-red-500 text-center font-bold">Error loading archives</p>`;
    }
}

populateArchiveDropdown();

document.addEventListener("click", () => {
    document.querySelectorAll('#globalGearWrapper > div, #globalHelpWrapper > div').forEach(el => {
        if (el.id.includes('Dropdown')) el.classList.add('hidden');
    });

    const archiveMenu       = document.getElementById('archiveDropdown');
    const mobileTabDrop     = document.getElementById('mobileTabDropdown');
    const quizTimeDrop      = document.getElementById('quizTimeDropdown');
    const quizSampleDrop    = document.getElementById('quizSampleDropdown');
    const quizModeDrop      = document.getElementById('quizModeDropdown');

    if (archiveMenu)    archiveMenu     .classList.add('hidden');
    if (mobileTabDrop)  {mobileTabDrop  .classList.add('hidden'); mobileTabDrop.classList.remove('flex'); }
    if (quizTimeDrop)   quizTimeDrop    .classList.add('hidden');
    if (quizSampleDrop) quizSampleDrop  .classList.add('hidden');
    if (quizModeDrop)   quizModeDrop    .classList.add('hidden');

    closeAllRoundDropdowns();
});

const roundSliceCache       = new Map();
let currentRoundMode        = 'all';
let selectedRoundAt         = 1;
let selectedRoundBefore     = 3;
let selectedRoundAfter      = 1;
let selectedBetweenStart    = 2;
let selectedBetweenEnd      = 3;
let roundRequestSeq         = 0;

if (window.fullDashboardData) roundSliceCache.set('all', window.fullDashboardData);

function closeAllRoundDropdowns(exceptId = null) {document.querySelectorAll('.round-dropdown').forEach(el => {if (el.id !== exceptId) {
    el.classList.add    ('hidden');
    el.classList.remove ('flex');
}})}

function populateRoundOptions(dropdownId, minRound, maxRound, kind) {
    const dropdown = document.getElementById(dropdownId);
    if (!dropdown) return;

    if (minRound > maxRound) {
        dropdown.innerHTML = '';
        return;
    }

    const buttons = [];
    for (let r = minRound; r <= maxRound; r++) buttons.push(`<button onclick="selectRoundValue('${kind}', ${r}, event)">R${r}</button>`);

    dropdown.innerHTML = buttons.join('');
}

function syncRoundSelectionLabels() {
    const atLbl     = document.getElementById('roundAtLabel');
    const beforeLbl = document.getElementById('roundBeforeLabel');
    const afterLbl  = document.getElementById('roundAfterLabel');
    const bStartLbl = document.getElementById('roundBetweenStartLabel');
    const bEndLbl   = document.getElementById('roundBetweenEndLabel');

    if (atLbl)      atLbl       .innerText = `R${selectedRoundAt}`;
    if (beforeLbl)  beforeLbl   .innerText = `R${selectedRoundBefore}`;
    if (afterLbl)   afterLbl    .innerText = `R${selectedRoundAfter}`;
    if (bStartLbl)  bStartLbl   .innerText = `R${selectedBetweenStart}`;
    if (bEndLbl)    bEndLbl     .innerText = `R${selectedBetweenEnd}`;
}

function getActiveRoundRange() {
    if (currentRoundMode === 'at')      return [selectedRoundAt,        selectedRoundAt];
    if (currentRoundMode === 'before')  return [1,                      selectedRoundBefore - 1];
    if (currentRoundMode === 'after')   return [selectedRoundAfter + 1, totalRounds];
    if (currentRoundMode === 'between') return [selectedBetweenStart,   selectedBetweenEnd];

    return null;
}

async function loadAndApplyCurrentRoundRange() {
    const range     = getActiveRoundRange();
    const cacheKey  = range ? `${range[0]}-${range[1]}` : 'all';
    const reqId     = ++roundRequestSeq;
    let payload     = roundSliceCache.get(cacheKey);

    if (!payload) {
        try {
            const response = await fetch(`jsons/rounds/${cacheKey}.json`);
            if (!response.ok) throw new Error(`HTTP ${response.status}`);

            payload = await response.json();
            roundSliceCache.set(cacheKey, payload);
        } catch (err) {
            console.error(`Failed to load round slice ${cacheKey}:`, err);
            return;
        }
    }

    if (reqId                                   !== roundRequestSeq)    return;
    if (typeof window.applyDashboardPayload     === 'function')         window.applyDashboardPayload    (payload);
    if (typeof window.applySearchRoundFilter    === 'function')         window.applySearchRoundFilter   (range ? range[0] : null, range ? range[1] : null);
    if (typeof window.refreshPlayerTab          === 'function')         window.refreshPlayerTab         ();
    if (typeof renderTourTable                  === 'function')         renderTourTable                 ();
    if (typeof renderTeamTable                  === 'function')         renderTeamTable                 ();
    if (typeof renderTierCharts                 === 'function')         renderTierCharts                ();
    if (typeof window.refreshSongTab            === 'function')         window.refreshSongTab           ();
    if (typeof window.refreshGuessListTab       === 'function')         window.refreshGuessListTab      ();

    const quizActive = document.getElementById('quizActiveScreen');
    if (quizActive && !quizActive.classList.contains('hidden') && typeof exitQuizEngine === 'function') exitQuizEngine();

    setupTooltipListeners();
    window.dispatchEvent(new Event('resize'));
}

window.toggleRoundDropdown = function(event, dropdownId) {
    event.stopPropagation();

    const target = document.getElementById(dropdownId);
    if (!target) return;

    const wasHidden = target.classList.contains('hidden');
    closeAllRoundDropdowns(dropdownId);

    const archiveMenu   = document.getElementById('archiveDropdown');
    const mobileTabDrop = document.getElementById('mobileTabDropdown');

    if (archiveMenu) archiveMenu.classList.add('hidden');

    if (mobileTabDrop)  {
        mobileTabDrop.classList.add     ('hidden');
        mobileTabDrop.classList.remove  ('flex');
    }

    document.querySelectorAll('#globalGearWrapper > div, #globalHelpWrapper > div').forEach(el => {if (el.id.includes('Dropdown')) el.classList.add('hidden')});

    if (wasHidden) {
        target.classList.remove ('hidden');
        target.classList.add    ('flex');
    } else {
        target.classList.add    ('hidden');
        target.classList.remove ('flex');
    }
};

window.selectRoundMode = function(mode) {
    if (mode === 'before'   && totalRounds < 3) return;
    if (mode === 'after'    && totalRounds < 3) return;
    if (mode === 'between'  && totalRounds < 4) return;

    closeAllRoundDropdowns();
    currentRoundMode = mode;

    const modeBtns = {
        all     : document.getElementById('roundModeAllBtn'),
        at      : document.getElementById('roundModeAtBtn'),
        before  : document.getElementById('roundModeBeforeBtn'),
        after   : document.getElementById('roundModeAfterBtn'),
        between : document.getElementById('roundModeBetweenBtn'),
    };

    Object.entries(modeBtns).forEach(([k, btn]) => {if (btn) btn.classList.toggle('active-round-mode', k === mode)});

    const pickers = {
        at      : document.getElementById('roundAtPicker'),
        before  : document.getElementById('roundBeforePicker'),
        after   : document.getElementById('roundAfterPicker'),
        between : document.getElementById('roundBetweenPicker'),
    };

    Object.entries(pickers).forEach(([k, el]) => {
        if (!el) return;

        const show = (k === mode);
        el.classList.toggle('hidden', !show);

        if (k === 'between') el.classList.toggle('inline-flex', show);
    });

    syncRoundSelectionLabels        ();
    loadAndApplyCurrentRoundRange   ();
};

window.selectRoundValue = function(kind, roundNum, event) {
    if (event) event.stopPropagation();
    closeAllRoundDropdowns();

    if      (kind === 'at')     selectedRoundAt     = Math.max(1, Math.min(totalRounds,     roundNum));
    else if (kind === 'before') selectedRoundBefore = Math.max(3, Math.min(totalRounds,     roundNum));
    else if (kind === 'after')  selectedRoundAfter  = Math.max(1, Math.min(totalRounds - 2, roundNum));

    else if (kind === 'betweenStart') {
        selectedBetweenStart = Math.max(2, Math.min(totalRounds - 2, roundNum));
        if (selectedBetweenEnd <= selectedBetweenStart) selectedBetweenEnd = selectedBetweenStart + 1;

        selectedBetweenEnd = Math.min(totalRounds - 1, selectedBetweenEnd);
        populateRoundOptions('roundBetweenEndDropdown', selectedBetweenStart + 1, totalRounds - 1, 'betweenEnd');
    }
    else if (kind === 'betweenEnd') selectedBetweenEnd = Math.max(selectedBetweenStart + 1, Math.min(totalRounds - 1, roundNum));

    syncRoundSelectionLabels        ();
    loadAndApplyCurrentRoundRange   ();
};

function initRoundSelection() {
    const row = document.getElementById('roundSelectionRow');
    if (!row || !totalRounds || totalRounds < 2) return;

    row.classList.remove    ('hidden');
    row.classList.add       ('flex');

    selectedRoundAt         = 1;
    selectedRoundBefore     = Math.min(totalRounds, 3);
    selectedRoundAfter      = 1;
    selectedBetweenStart    = 2;
    selectedBetweenEnd      = Math.min(totalRounds - 1, 3);

    const beforeBtn     = document.getElementById('roundModeBeforeBtn');
    const afterBtn      = document.getElementById('roundModeAfterBtn');
    const betweenBtn    = document.getElementById('roundModeBetweenBtn');

    if (beforeBtn)  beforeBtn   .disabled = totalRounds < 3;
    if (afterBtn)   afterBtn    .disabled = totalRounds < 3;
    if (betweenBtn) betweenBtn  .disabled = totalRounds < 4;

    populateRoundOptions('roundAtDropdown', 1, totalRounds, 'at');

    if (totalRounds >= 3) {
        populateRoundOptions('roundBeforeDropdown', 3, totalRounds,     'before');
        populateRoundOptions('roundAfterDropdown',  1, totalRounds - 2, 'after');
    }

    if (totalRounds >= 4) {
        populateRoundOptions('roundBetweenStartDropdown',   2,                          totalRounds - 2, 'betweenStart');
        populateRoundOptions('roundBetweenEndDropdown',     selectedBetweenStart + 1,   totalRounds - 1, 'betweenEnd');
    }

    syncRoundSelectionLabels();
}

initRoundSelection();

let lastIsMobile = window.innerWidth <= 640;

window.addEventListener("resize", debounce(() => {
    const nowIsMobile = window.innerWidth <= 640;

    if (nowIsMobile !== lastIsMobile) {
        lastIsMobile = nowIsMobile;

        if (typeof renderTierCharts         === 'function') renderTierCharts        ();
        if (typeof renderSongHeatmap        === 'function') renderSongHeatmap       ();
        if (typeof renderGuessScatterChart  === 'function') renderGuessScatterChart ();
        if (typeof renderListChart          === 'function') renderListChart         ();
    }
}, 200));

const stopProp = (e) => e.stopPropagation();

[
    'playerColumnSettingsDropdown',
    'tierSettingsDropdown',
    'guessSettingsDropdown',
    'columnSettingsDropdown',
    'quizSettingsDropdown',
    'playerGuideDropdown',
    'tierGuideDropdown',
    'songGuideDropdown',
    'guessGuideDropdown',
    'searchGuideDropdown',
    'quizGuideDropdown',
    'archiveDropdown'
].forEach(id => {
    const el = document.getElementById(id);
    if (el) el.addEventListener("click", stopProp);
});

const formatAndSortSongsList = (list, prefixBullets = true) => {return list
    .sort((a, b) => {
        const cleanA = (a.startsWith('✓') || a.startsWith('✗')) ? a.slice(2) : a;
        const cleanB = (b.startsWith('✓') || b.startsWith('✗')) ? b.slice(2) : b;
        return cleanA.toLowerCase().localeCompare(cleanB.toLowerCase());
    })
    .map(s => (s.startsWith('✓') || s.startsWith('✗') || !prefixBullets) ? s : `• ${s}`);
};

const sampleLargeSongList = (displaySongs) => {
    const ticks     = displaySongs.filter(s => s.startsWith('✓')).sort((a, b) => a.toLowerCase().localeCompare(b.toLowerCase()));
    const crosses   = displaySongs.filter(s => s.startsWith('✗')).sort((a, b) => a.toLowerCase().localeCompare(b.toLowerCase()));

    return [...ticks, ...crosses];
};

window.translateHoverText = function(textArray) {
    const sourceData = (window.allSearchData && window.allSearchData.length > 0) ? window.allSearchData : globalSearchData;
    if (!sourceData || sourceData.length === 0) return textArray;

    return textArray.map(line => {
        if (typeof line !== 'string') return line;
        let translatedLine = line;

        for (let i = 0; i < sourceData.length; i++) {
            const s     = sourceData[i];
            const jp    = s.romaji  || "";
            const en    = s.english || "";

            if (!jp || !en || jp === en) continue;

            if (currentSearchLang === "EN") {
                if (translatedLine.includes(jp + " (OP") || translatedLine.includes(jp + " (ED") || translatedLine.includes(jp + " (IN")) {
                    translatedLine = translatedLine.replace(jp + " (", en + " (");
                    break;
                }
            }

            else {
                if (translatedLine.includes(en + " (OP") || translatedLine.includes(en + " (ED") || translatedLine.includes(en + " (IN")) {
                    translatedLine = translatedLine.replace(en + " (", jp + " (");
                    break;
                }
            }
        }

        return translatedLine;
    });
};

function setupTooltipListeners() {
    const tooltipNode   = document.getElementById('customJsTooltip');
    let hideTimeout     = null;

    function positionTooltip(e) {
        if (tooltipNode.classList.contains('is-hovered')) return;
        tooltipNode.style.display = 'block';

        const tooltipWidth  = tooltipNode.offsetWidth; 
        const tooltipHeight = tooltipNode.offsetHeight;

        let xPos = e.pageX + 15;
        let yPos = e.pageY + 15;

        if (e.clientX + 15 + tooltipWidth   > window.innerWidth)    xPos = e.pageX - tooltipWidth   - 15;
        if (e.clientY + 15 + tooltipHeight  > window.innerHeight)   yPos = e.pageY - tooltipHeight  - 15;

        const maxLeft = window.scrollX + window.innerWidth - tooltipWidth - 8;

        if (xPos > maxLeft)         xPos = maxLeft;
        if (xPos < window.scrollX)  xPos = window.scrollX + 8;
        if (yPos < window.scrollY)  yPos = window.scrollY + 8;

        tooltipNode.style.left  = xPos + 'px';
        tooltipNode.style.top   = yPos + 'px';
    }

    function clearHideTimeout() {
        if (hideTimeout) {
            clearTimeout(hideTimeout);
            hideTimeout = null;
        }
    }

    function requestHideTooltip() {
        clearHideTimeout();

        hideTimeout = setTimeout(() => {
            if (!tooltipNode.classList.contains('is-hovered')) {
                tooltipNode.style.display           = 'none';
                tooltipNode.style.backgroundColor   = 'black';
                tooltipNode.style.color             = 'white';
                tooltipNode.style.maxHeight         = '';
                tooltipNode.style.overflowY         = '';
            }
        }, 100);
    }

    if (tooltipNode && !tooltipNode._bound) {
        tooltipNode._bound = true;

        tooltipNode.addEventListener('mouseenter', () => {
            clearHideTimeout();
            tooltipNode.classList.add('is-hovered');
        });

        tooltipNode.addEventListener('mouseleave', () => {
            tooltipNode.classList.remove('is-hovered');
            requestHideTooltip();
        });

        document.addEventListener('touchstart', (e) => {
            if (tooltipNode.style.display === 'block' && !tooltipNode.contains(e.target) && !e.target.closest('[data-metric], td[data-songs]')) {
                tooltipNode.classList.remove('is-hovered');

                tooltipNode.style.display           = 'none';
                tooltipNode.style.backgroundColor   = 'black';
                tooltipNode.style.color             = 'white';
                tooltipNode.style.maxHeight         = '';
                tooltipNode.style.overflowY         = '';
            }
        }, {passive: true});

        window.addEventListener('wheel', (e) => {
            if (tooltipNode.style.display === 'block') {
                const rect          = tooltipNode.getBoundingClientRect();
                const isOverTooltip = (
                    e.clientX >= rect.left && e.clientX <= rect.right &&
                    e.clientY >= rect.top && e.clientY <= rect.bottom
                );

                if (tooltipNode.scrollHeight > tooltipNode.clientHeight) {
                    e.preventDefault();
                    tooltipNode.scrollTop += e.deltaY;
                }
            }
        }, {passive: false});
    }

    document.querySelectorAll('[data-metric]').forEach(th => {
        const metricKey = th.getAttribute('data-metric');
        if (!colExplanations[metricKey]) return;

        th.removeEventListener('mouseenter',    th._handlerEnter);
        th.removeEventListener('mousemove',     positionTooltip);
        th.removeEventListener('mouseleave',    th._handlerLeave);

        th._handlerEnter = (e)  => { clearHideTimeout(); tooltipNode.innerHTML = colExplanations[metricKey]; positionTooltip(e); };
        th._handlerLeave = ()   => { requestHideTooltip(); };

        th.addEventListener('mouseenter', th._handlerEnter);
        th.addEventListener('mousemove',  positionTooltip);
        th.addEventListener('mouseleave', th._handlerLeave);
    });

    document.querySelectorAll('td[data-songs]').forEach(td => {
        td.addEventListener('mouseenter', (e) => {
            try {
                clearHideTimeout();

                const songs = JSON.parse(decodeURIComponent(td.getAttribute('data-songs')));
                if (!songs || songs.length === 0) return;

                if      (td.classList.contains('highlight-best'))   {tooltipNode.style.backgroundColor = c2;        tooltipNode.style.color = 'white';}
                else if (td.classList.contains('highlight-worst'))  {tooltipNode.style.backgroundColor = c0;        tooltipNode.style.color = 'white';}
                else                                                {tooltipNode.style.backgroundColor = 'black';   tooltipNode.style.color = 'white';}

                const metricName = td.getAttribute('data-metric');

                if (metricName === "Off GR") {
                    let cleanSongs      = [...songs];
                    let fractionHeader  = "";

                    if (cleanSongs.length > 0 && (/^\d+\/\d+$/.test(cleanSongs[0]) || /^\d+-\d+-\d+$/.test(cleanSongs[0]))) {
                        fractionHeader = `<b>${cleanSongs[0]}</b>`;
                        cleanSongs.shift();
                    }

                    else {
                        let total           = cleanSongs.length;
                        let correctCount    = cleanSongs.filter(s => s.startsWith('✓')).length;
                        fractionHeader      = `<b>${correctCount}/${total}</b>`;
                    }

                    let correctSongs    = cleanSongs.filter(s => s.startsWith('✓')).map(s => s.slice(2));
                    correctSongs        = window.translateHoverText(correctSongs);
                    let displaySongs    = formatAndSortSongsList(correctSongs, true);

                    tooltipNode.style.maxHeight = '300px';
                    tooltipNode.style.overflowY = 'auto';
                    tooltipNode.innerHTML       = `${fractionHeader}<br>${displaySongs.join('<br>')}`;

                    positionTooltip(e);
                    return;
                }

                let displaySongs        = [...songs];
                displaySongs            = window.translateHoverText(displaySongs);
                const isPlayerSubHover  = td.parentNode.firstElementChild === td;

                if (songs.length === 1 && !songs[0].startsWith('✓') && !songs[0].startsWith('✗') && songs[0].includes('/')) {
                    tooltipNode.innerHTML = songs[0];
                    positionTooltip(e);
                    return;
                }

                if (songs.some(s => s.startsWith("Minimum:"))) {
                    const metricName = td.getAttribute('data-player-metric') || (typeof activePlayerHeadersConfig !== 'undefined' && activePlayerHeadersConfig[td.cellIndex] ? activePlayerHeadersConfig[td.cellIndex].name : "");

                    if (metricName === "Median Vintage Hit") {
                        displaySongs = displaySongs.map(line => {
                            if (line.startsWith("Standard Deviation:")) return line.replace(/:\s*([0-9.]+)/g, (match, p1) => `: ${parseFloat(p1).toFixed(2)} years`);
                            return line.replace(/:\s*([0-9.]+)/g, (match, p1) => {return `: ${parseFloatToVintage(parseFloat(p1))}`;});
                        });
                    }

                    tooltipNode.innerHTML = displaySongs.join('<br>');
                    positionTooltip(e);
                    return;
                }

                const isTeamWinRecordColumn = td.getAttribute('data-metric') === "Win Record" || /^\d+-\d+-\d+$/.test(songs[0]);
                const fractionRegex         = /^\d+\/\d+$/;
                const containsRegex         = fractionRegex.test(songs[0]);
                let fractionHeader          = "";

                if (isTeamWinRecordColumn) {
                    const hasHeader = /^\d+-\d+-\d+$/.test(songs[0]);
                    if (hasHeader) displaySongs.shift();

                    tooltipNode.style.maxHeight = '300px';
                    tooltipNode.style.overflowY = 'auto';
                    tooltipNode.innerHTML       = displaySongs.join('<br>');

                    positionTooltip(e);
                    return;
                }

                if (containsRegex) {
                    fractionHeader = `<b>${songs[0]}</b>`;
                    displaySongs.shift();
                }

                if (containsRegex)  displaySongs = sampleLargeSongList(displaySongs).map(s => (s.startsWith('✓') || s.startsWith('✗') || !isPlayerSubHover) ? s : `• ${s}`);
                else                displaySongs = formatAndSortSongsList(displaySongs, !isPlayerSubHover);

                tooltipNode.style.maxHeight = '300px';
                tooltipNode.style.overflowY = 'auto';
                tooltipNode.innerHTML       = containsRegex ? `${fractionHeader}<br>${displaySongs.join('<br>')}` : displaySongs.join('<br>');

                positionTooltip(e);
            }

            catch (err) {}
        });

        td.addEventListener('mousemove',    positionTooltip);
        td.addEventListener('mouseleave',   requestHideTooltip);
    });

    document.querySelectorAll('[data-quiz-hover]').forEach(el => {
        el.removeEventListener('mouseenter',    el._quizEnter);
        el.removeEventListener('mousemove',     el._quizMove);
        el.removeEventListener('mouseleave',    el._quizLeave);

        el._quizEnter = (e) => {
            clearHideTimeout();
            if (el.id !== "quizResolutionLabel" && el.scrollWidth <= el.clientWidth) return;

            const rawText = decodeURIComponent(el.getAttribute('data-quiz-hover'));
            if (!rawText) return;

            tooltipNode.style.backgroundColor   = 'black';
            tooltipNode.style.color             = 'white';
            tooltipNode.style.border            = 'none';
            tooltipNode.innerHTML               = `<b>${rawText}</b>`;

            positionTooltip(e);
        };

        el._quizMove = (e) => {
            if (el.id !== "quizResolutionLabel" && el.scrollWidth <= el.clientWidth) return;
            positionTooltip(e);
        };

        el._quizLeave = () => { 
            requestHideTooltip();

            tooltipNode.style.display   = 'none';
            tooltipNode.innerHTML       = '';
        };

        el.addEventListener('mouseenter', el._quizEnter);
        el.addEventListener('mousemove',  el._quizMove);
        el.addEventListener('mouseleave', el._quizLeave);
    });
}