let startTime;
let elapsedTime = 0;
let timerInterval;
let history = [];
let stoppedTime = 0;
let isSortedByCategory = false;

const display = document.querySelector('.display');
const startBtn = document.getElementById('startBtn');
const stopBtn = document.getElementById('stopBtn');
const resetBtn = document.getElementById('resetBtn');
const addTaskBtn = document.getElementById('addTaskBtn');
const exportBtn = document.getElementById('exportBtn');
const studyTitle = document.getElementById('studyTitle');
const category = document.getElementById('category');

const tekniskOptions = [
    '(Teknisk) Oppfølging/Oppdatering',
    '(Teknisk) Takke-/bekreftelsesmail',
    '(Teknisk) SIM-barrier',
    'Teknisk sak u/eskalering',
    'Teknisk sak m/eskalering',
    'eSIM Bestilling',
    'MBB Swop'
];

const backofficeOptions = [
    'Sperreliste Phonepartner/Express Bank',
    'Sjekket OK',
    'SMS-varsel',
    'Terminert delbetaling',
    'Kun sperring',
    'Eierskifte',
    'Utført',
    'Ikke kontakt',
    'Avsluttet',
    'Oppfølging',
    'Close fee',
    'Navneendring',
    'Øke antall abonnement',
    'Purrestoppliste (pr linje)',
    'Feileskalering (BO, Reklamasjon, Ordrehåndtering)',
    'E-post',
    'Utsette saker/Oppfølging',
    'Feilportering',
    'Tagging',
    'Resending',
    'Avsluttet',
    '1 og 2 gang',
    'Unreadable 1, 2 og 3',
    'Faktura i retur',
    'Manuell importering',
    'Adresse funnet/utring',
    'Oppfølging med sperring/avvikling',
    'Oppfølging betalt',
    'Kreditering',
    'Kreditert m/selvattestering i Navi',
    'Død',
    'Avventer sluttfaktura',
    'Sluttfaktura OK',
    'Oppfølging - Eierskifte',
    'Tapsføring',
    'Oppfølging - experian',
    'Spesifisert faktura',
    'Tvangsavvikling',
    'SMS-varsel',
    'Avviklet',
    'Sjekket/OK',
    'Kvittering',
    'Behandling av kvittering',
    'Sperreliste',
    'Robo - sende stengefil/åpnefil',
    'Manuell behandling av sperreliste:',
    'Sperret',
    'Betalt/OK',
    'Prisplanendring m/close fee',
    'Takkemail',
    'Innholdstjenester',
    'Kontakt med CPA-lev',
    'Kreditering',
    'Kreditering i manny m/selvattestering',
    'Avdragsordning',
    'Behandling av forespørsel',
    'Oppfølging',
    'Tilbakebetaling',
    'Visma kontakt',
    'Posthåndtering',
    'Scanne',
    'Behandle scanning',
    'SIM i retur - makulering(pr sim)',
    'Postutsendelse',
    'Sende utbetalingsliste (pr kunde)'
];

category.addEventListener('change', function() {
    studyTitle.innerHTML = '<option value="">Oppgave</option>';
    if (category.value === 'teknisk2linje') {
        tekniskOptions.forEach(opt => {
            const option = document.createElement('option');
            option.value = opt;
            option.textContent = opt;
            studyTitle.appendChild(option);
        });
    } else if (category.value === 'backoffice') {
        backofficeOptions.forEach(opt => {
            if (opt.trim().toLowerCase() !== 'nye') {
                const option = document.createElement('option');
                option.value = opt;
                option.textContent = opt;
                studyTitle.appendChild(option);
            }
        });
    }
});

let tekniskDatalist;

const notes = document.getElementById('notes');
const historyList = document.getElementById('historyList');
const resetModal = document.getElementById('resetModal');
const modalYes = document.getElementById('modalYes');
const modalNo = document.getElementById('modalNo');

// Load history from local storage
function loadHistory() {
    const savedHistory = localStorage.getItem('stopwatchHistory');
    if (savedHistory) {
        history = JSON.parse(savedHistory);
        updateHistoryList();
    }
}

// Save history to local storage
function saveHistory() {
    localStorage.setItem('stopwatchHistory', JSON.stringify(history));
}

// Sort history by category
function sortHistory() {
    if (isSortedByCategory) {
        history.sort((a, b) => a.category.localeCompare(b.category));
    } else {
        history.sort((a, b) => new Date(b.date) - new Date(a.date));
    }
    updateHistoryList();
}

function formatTime(ms) {
    const date = new Date(ms);
    return date.toISOString().substr(11, 8);
}

function updateDisplay() {
    const currentTime = Date.now();
    const totalElapsed = elapsedTime + (currentTime - startTime);
    display.textContent = formatTime(totalElapsed);
}

function addTaskToHistory() {
    const historyItem = {
        id: Date.now(),
        title: studyTitle.value || 'Uten tittel',
        category: category.value || 'Ukjent',
        notes: notes.value,
        time: stoppedTime,
        date: new Date().toLocaleString()
    };
    
    history.unshift(historyItem);
    if (isSortedByCategory) {
        sortHistory();
    } else {
        updateHistoryList();
    }
    saveHistory();
    
    // Reset input fields
    studyTitle.value = '';
    category.value = '';
    notes.value = '';
}

function deleteMeasurement(id) {
    history = history.filter(item => item.id !== id);
    sortHistory();
    saveHistory();
}

function updateHistoryList() {
    historyList.innerHTML = '';
    history.forEach((item) => {
        const historyItem = document.createElement('div');
        historyItem.className = 'history-item';
        historyItem.innerHTML = `
            <div class="history-item-content">
                <strong>${item.title}</strong><br>
                <small>${item.category} - ${item.date}</small>
                ${item.notes ? `<br><small>${item.notes}</small>` : ''}
            </div>
            <div class="history-item-time">
                ${formatTime(item.time)}
            </div>
            <button class="btn-delete" onclick="deleteMeasurement(${item.id})">×</button>
        `;
        historyList.appendChild(historyItem);
    });
}

function exportToExcel() {
    if (history.length === 0) {
        alert('Ingen målinger å eksportere');
        return;
    }

    // Create worksheet data
    const wsData = [
        ['Tidsstudie - Rapport'], // Title
        ['Generert: ' + new Date().toISOString().split('T')[0] + ' ' + new Date().toLocaleTimeString()], // Generation date
        [''], // Empty row
        ['Oppgavetittel', 'Kategori', 'Tid', 'Dato', 'Notater'] // Headers
    ];

    // Add measurements
    history.forEach(item => {
        wsData.push([
            item.title,
            item.category,
            formatTime(item.time),
            item.date,
            item.notes || ''
        ]);
    });

    // Add summary
    const totalTime = history.reduce((sum, item) => sum + item.time, 0);
    const avgTime = totalTime / history.length;
    
    wsData.push(['']); // Empty row
    wsData.push(['Sammendrag', '', '', '', '']);
    wsData.push(['Antall målinger:', history.length, '', '', '']);
    wsData.push(['Total tid:', formatTime(totalTime), '', '', '']);
    wsData.push(['Gjennomsnittstid:', formatTime(avgTime), '', '', '']);

    // Create worksheet
    const ws = XLSX.utils.aoa_to_sheet(wsData);

    // Set column widths
    const wscols = [
        {wch: 30}, // Title
        {wch: 15}, // Category
        {wch: 10}, // Time
        {wch: 20}, // Date
        {wch: 40}  // Notes
    ];
    ws['!cols'] = wscols;

    // Create workbook
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, "Tidsstudier");

    // Generate Excel file
    const fileName = `tidsstudie_rapport_${new Date().toISOString().split('T')[0]}.xlsx`;
    XLSX.writeFile(wb, fileName);
}

startBtn.addEventListener('click', () => {
    startTime = Date.now();
    timerInterval = setInterval(updateDisplay, 10);
    startBtn.disabled = true;
    stopBtn.disabled = false;
    addTaskBtn.disabled = true;
});

stopBtn.addEventListener('click', () => {
    clearInterval(timerInterval);
    elapsedTime += Date.now() - startTime;
    stoppedTime = elapsedTime;
    startBtn.disabled = false;
    stopBtn.disabled = true;
    addTaskBtn.disabled = false;
});

resetBtn.addEventListener('click', () => {
    clearInterval(timerInterval);
    elapsedTime = 0;
    stoppedTime = 0;
    display.textContent = '00:00:00';
    startBtn.disabled = false;
    stopBtn.disabled = true;
    addTaskBtn.disabled = true;
    
    // Reset input fields
    studyTitle.value = '';
    category.value = '';
    notes.value = '';
});

addTaskBtn.addEventListener('click', addTaskToHistory);
exportBtn.addEventListener('click', exportToExcel);

// Keyboard shortcuts
document.addEventListener('keydown', (e) => {
    // Ikke bruk hotkeys hvis søkefeltet er i fokus
    const active = document.activeElement;
    if (active && (active.id === 'fdSearchInput')) return;
    // Space for start/stop
    if (e.code === 'Space') {
        e.preventDefault();
        if (startBtn.disabled) {
            stopBtn.click();
        } else {
            startBtn.click();
        }
    }
    // R for reset
    if (e.code === 'KeyR') {
        e.preventDefault();
        resetBtn.click();
    }
    // A for add task
    if (e.code === 'KeyA' && !addTaskBtn.disabled) {
        e.preventDefault();
        addTaskBtn.click();
    }
});

// Initialize
document.addEventListener('DOMContentLoaded', () => {
    loadHistory();
    // Add event listener for category sort button
    document.getElementById('sortByCategory').addEventListener('click', () => {
        isSortedByCategory = !isSortedByCategory;
        sortHistory();
        updateSortButton();
    });
    // Trigger page load animasjon
    document.body.classList.add('page-loaded');
});

function updateSortButton() {
    const button = document.getElementById('sortByCategory');
    if (isSortedByCategory) {
        button.classList.add('active');
    } else {
        button.classList.remove('active');
    }
}

// Music Player
const musicBtn = document.getElementById('musicBtn');
const musicPlayer = document.querySelector('.music-player');
const playPauseBtn = document.getElementById('playPauseBtn');
const nextBtn = document.getElementById('nextBtn');
const currentSongDisplay = document.querySelector('.current-song');

const songs = [
    {
        title: 'Emotional',
        file: 'emotional-depth_medium-2-323008.mp3'
    },
    {
        title: 'Serenity',
        file: 'serenity-329278.mp3'
    }
];

let currentSongIndex = 0;
let audio = new Audio(songs[currentSongIndex].file);
let isPlaying = false;

// Toggle music player visibility
musicBtn.addEventListener('click', () => {
    musicPlayer.classList.toggle('active');
});

// Play/Pause functionality
playPauseBtn.addEventListener('click', () => {
    if (isPlaying) {
        audio.pause();
        playPauseBtn.innerHTML = '<i class="fas fa-play"></i>';
    } else {
        audio.play();
        playPauseBtn.innerHTML = '<i class="fas fa-pause"></i>';
    }
    isPlaying = !isPlaying;
});

// Next song functionality
nextBtn.addEventListener('click', () => {
    currentSongIndex = (currentSongIndex + 1) % songs.length;
    audio.src = songs[currentSongIndex].file;
    currentSongDisplay.textContent = songs[currentSongIndex].title;
    if (isPlaying) {
        audio.play();
    }
});

// Update current song display when song changes
audio.addEventListener('ended', () => {
    currentSongIndex = (currentSongIndex + 1) % songs.length;
    audio.src = songs[currentSongIndex].file;
    currentSongDisplay.textContent = songs[currentSongIndex].title;
    if (isPlaying) {
        audio.play();
    }
});

// Help Widget
const helpButton = document.querySelector('.help-button');
const helpContent = document.querySelector('.help-content');

helpButton.addEventListener('click', () => {
    if (!helpContent.classList.contains('active')) {
        helpContent.classList.remove('bounce-out');
        helpContent.classList.add('active', 'bounce-in');
        helpContent.addEventListener('animationend', function handler() {
            helpContent.classList.remove('bounce-in');
            helpContent.removeEventListener('animationend', handler);
        });
    } else {
        helpContent.classList.remove('bounce-in');
        helpContent.classList.add('bounce-out');
        helpContent.addEventListener('animationend', function handler() {
            helpContent.classList.remove('active', 'bounce-out');
            helpContent.removeEventListener('animationend', handler);
        });
    }
});

// Close help content when clicking outside
document.addEventListener('click', (e) => {
    if (!helpButton.contains(e.target) && !helpContent.contains(e.target)) {
        if (helpContent.classList.contains('active')) {
            helpContent.classList.remove('bounce-in');
            helpContent.classList.add('bounce-out');
            helpContent.addEventListener('animationend', function handler() {
                helpContent.classList.remove('active', 'bounce-out');
                helpContent.removeEventListener('animationend', handler);
            });
        }
    }
});

// End of file 

resetAllBtn.addEventListener('click', () => {
    resetModal.style.display = 'flex';
});

modalYes.addEventListener('click', () => {
    // Slett alt fra localStorage og tøm historikk
    localStorage.removeItem('stopwatchHistory');
    history = [];
    updateHistoryList();
    // Nullstill alle input-felt og klokke
    elapsedTime = 0;
    stoppedTime = 0;
    display.textContent = '00:00:00';
    studyTitle.value = '';
    category.value = '';
    notes.value = '';
    startBtn.disabled = false;
    stopBtn.disabled = true;
    addTaskBtn.disabled = true;
    resetModal.style.display = 'none';
});

modalNo.addEventListener('click', () => {
    resetModal.style.display = 'none';
});

// Lukk modal hvis man klikker utenfor boksen
resetModal.addEventListener('click', (e) => {
    if (e.target === resetModal) {
        resetModal.style.display = 'none';
    }
});

category.addEventListener('change', function() {
    if (category.value === 'teknisk2linje') {
        if (!tekniskDatalist) {
            tekniskDatalist = document.createElement('datalist');
            tekniskDatalist.id = 'teknisk-tasks';
            tekniskOptions.forEach(opt => {
                const option = document.createElement('option');
                option.value = opt;
                tekniskDatalist.appendChild(option);
            });
            document.body.appendChild(tekniskDatalist);
        }
        studyTitle.setAttribute('list', 'teknisk-tasks');
    } else {
        studyTitle.removeAttribute('list');
    }
});