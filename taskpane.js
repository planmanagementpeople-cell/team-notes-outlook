/* =========================================================
   Team Notes — Outlook Add-in
   Real-time shared notes per email via Firebase
   ========================================================= */

// ── Firebase config ──────────────────────────────────────
var firebaseConfig = {
  apiKey: "AIzaSyDr0kQURa9f0xwQLPPcex2yH5fbzIU36lk",
  authDomain: "myp-invoice-flags.firebaseapp.com",
  databaseURL: "https://myp-invoice-flags-default-rtdb.asia-southeast1.firebasedatabase.app",
  projectId: "myp-invoice-flags",
  storageBucket: "myp-invoice-flags.firebasestorage.app",
  messagingSenderId: "839200094001",
  appId: "1:839200094001:web:a7975895af199b18492210"
};

firebase.initializeApp(firebaseConfig);
var db = firebase.database();

// ── Team members for @mentions ───────────────────────────
var TEAM_MEMBERS = ["AB", "SR", "JB", "KL"];

// ── State ────────────────────────────────────────────────
var currentUser = null;
var currentEmailKey = null;
var notesRef = null;
var resolvedRef = null;
var notesListener = null;
var resolvedListener = null;
var isResolved = false;
var mentionActive = false;
var mentionFilter = "";
var mentionStartPos = 0;
var selectedMentionIndex = 0;

// ── DOM elements ─────────────────────────────────────────
var setupScreen = document.getElementById("setup-screen");
var appScreen = document.getElementById("app-screen");
var noEmailScreen = document.getElementById("no-email-screen");
var usernameInput = document.getElementById("username-input");
var usernameSaveBtn = document.getElementById("username-save-btn");
var userBadge = document.getElementById("user-badge");
var resolveBtn = document.getElementById("resolve-btn");
var reopenBtn = document.getElementById("reopen-btn");
var resolvedBanner = document.getElementById("resolved-banner");
var connectionStatus = document.getElementById("connection-status");
var notesContainer = document.getElementById("notes-container");
var emptyState = document.getElementById("empty-state");
var inputArea = document.getElementById("input-area");
var noteInput = document.getElementById("note-input");
var sendBtn = document.getElementById("send-btn");
var mentionDropdown = document.getElementById("mention-dropdown");

// ── Initialise Office ────────────────────────────────────
Office.onReady(function (info) {
  if (info.host === Office.HostType.Outlook) {
    initApp();
  }
});

// Fallback: if Office.onReady doesn't fire (dev/testing outside Outlook)
setTimeout(function () {
  if (!currentUser && !setupScreen.style.display) {
    initApp();
  }
}, 2000);

function initApp() {
  // Check for saved username
  currentUser = localStorage.getItem("teamNotes_username");
  if (currentUser) {
    showMainApp();
  } else {
    showSetupScreen();
  }
}

// ── Setup screen ─────────────────────────────────────────
function showSetupScreen() {
  setupScreen.style.display = "flex";
  appScreen.style.display = "none";
  noEmailScreen.style.display = "none";
  usernameInput.focus();
}

usernameSaveBtn.addEventListener("click", saveUsername);
usernameInput.addEventListener("keydown", function (e) {
  if (e.key === "Enter") saveUsername();
});

function saveUsername() {
  var name = usernameInput.value.trim();
  if (!name) return;
  currentUser = name.toUpperCase();
  localStorage.setItem("teamNotes_username", currentUser);

  // Add user to team list if not already there
  if (TEAM_MEMBERS.indexOf(currentUser) === -1) {
    TEAM_MEMBERS.push(currentUser);
  }

  showMainApp();
}

// ── Main app ─────────────────────────────────────────────
function showMainApp() {
  setupScreen.style.display = "none";
  appScreen.style.display = "flex";
  noEmailScreen.style.display = "none";
  userBadge.textContent = currentUser;

  // Monitor Firebase connection state
  monitorConnection();

  // Get the current email
  loadCurrentEmail();
}

// ── Connection monitoring ────────────────────────────────
function monitorConnection() {
  var connRef = db.ref(".info/connected");
  connRef.on("value", function (snap) {
    if (snap.val() === true) {
      connectionStatus.classList.remove("active");
    } else {
      connectionStatus.classList.add("active");
    }
  });
}

// ── Email loading ────────────────────────────────────────
function loadCurrentEmail() {
  try {
    var item = Office.context.mailbox.item;
    if (!item) {
      showNoEmail();
      return;
    }

    // Get the internet message ID
    if (item.internetMessageId) {
      // internetMessageId is directly available
      onEmailIdReady(item.internetMessageId);
    } else if (item.getItemIdAsync) {
      // Try to get it via callback
      item.getItemIdAsync(function (result) {
        if (result.status === Office.AsyncResultStatus.Succeeded) {
          // Use itemId as fallback key
          onEmailIdReady(result.value);
        } else {
          // Last resort: use subject + date as key
          var fallbackKey = (item.subject || "unknown") + "_" + (item.dateTimeCreated || Date.now());
          onEmailIdReady(fallbackKey);
        }
      });
    } else {
      // Use whatever identifiers are available
      var fallbackKey = (item.subject || "unknown") + "_" + (item.dateTimeCreated || Date.now());
      onEmailIdReady(fallbackKey);
    }
  } catch (e) {
    // Outside Outlook context — show a demo/no-email state
    showNoEmail();
  }
}

function showNoEmail() {
  appScreen.style.display = "none";
  noEmailScreen.style.display = "flex";
}

function onEmailIdReady(messageId) {
  currentEmailKey = sanitiseFirebaseKey(messageId);
  subscribeToNotes();
}

// ── Firebase key sanitisation ────────────────────────────
function sanitiseFirebaseKey(key) {
  return key.replace(/[.@<>\[\]#$\/]/g, "_");
}

// ── Subscribe to notes ───────────────────────────────────
function subscribeToNotes() {
  // Clean up old listeners
  if (notesListener) {
    notesRef.off("value", notesListener);
  }
  if (resolvedListener) {
    resolvedRef.off("value", resolvedListener);
  }

  var emailRef = db.ref("email-notes/" + currentEmailKey);
  notesRef = emailRef.child("notes");
  resolvedRef = emailRef.child("resolved");

  // Listen for resolved state
  resolvedListener = resolvedRef.on("value", function (snap) {
    isResolved = snap.val() === true;
    updateResolvedUI();
  });

  // Listen for notes
  notesListener = notesRef.on("value", function (snap) {
    renderNotes(snap.val());
  });
}

// ── Render notes ─────────────────────────────────────────
function renderNotes(notesData) {
  // Clear existing notes (keep empty state element)
  var children = notesContainer.querySelectorAll(".note");
  for (var i = 0; i < children.length; i++) {
    children[i].remove();
  }

  if (!notesData) {
    emptyState.style.display = "flex";
    return;
  }

  emptyState.style.display = "none";

  // Convert to array and sort by timestamp
  var notesArr = [];
  for (var key in notesData) {
    if (notesData.hasOwnProperty(key)) {
      notesArr.push(notesData[key]);
    }
  }
  notesArr.sort(function (a, b) {
    return (a.timestamp || 0) - (b.timestamp || 0);
  });

  // Render each note
  for (var j = 0; j < notesArr.length; j++) {
    var note = notesArr[j];
    var noteEl = createNoteElement(note);
    notesContainer.appendChild(noteEl);
  }

  // Scroll to bottom
  notesContainer.scrollTop = notesContainer.scrollHeight;
}

function createNoteElement(note) {
  var div = document.createElement("div");
  div.className = "note";

  // Own message styling
  if (note.author === currentUser) {
    div.classList.add("own");
  }

  // Check if current user is mentioned
  var mentionPattern = new RegExp("@" + escapeRegex(currentUser) + "\\b", "i");
  if (mentionPattern.test(note.text)) {
    div.classList.add("mentioned");
  }

  // Author
  var authorEl = document.createElement("div");
  authorEl.className = "note-author";
  authorEl.textContent = note.author || "Unknown";
  div.appendChild(authorEl);

  // Text with @mentions highlighted
  var textEl = document.createElement("div");
  textEl.className = "note-text";
  textEl.innerHTML = renderMentions(escapeHtml(note.text || ""));
  div.appendChild(textEl);

  // Timestamp
  var timeEl = document.createElement("div");
  timeEl.className = "note-time";
  timeEl.textContent = formatTimestamp(note.timestamp);
  div.appendChild(timeEl);

  return div;
}

function renderMentions(text) {
  // Highlight @mentions
  return text.replace(/@(\w+)/g, '<span class="mention">@$1</span>');
}

function escapeHtml(str) {
  var div = document.createElement("div");
  div.appendChild(document.createTextNode(str));
  return div.innerHTML;
}

function escapeRegex(str) {
  return str.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
}

function formatTimestamp(ts) {
  if (!ts) return "";
  var d = new Date(ts);
  var months = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"];
  var day = d.getDate();
  var month = months[d.getMonth()];
  var hours = d.getHours();
  var mins = d.getMinutes();
  var ampm = hours >= 12 ? "PM" : "AM";
  hours = hours % 12 || 12;
  var minStr = mins < 10 ? "0" + mins : mins;
  return day + " " + month + ", " + hours + ":" + minStr + " " + ampm;
}

// ── Resolved state ───────────────────────────────────────
function updateResolvedUI() {
  if (isResolved) {
    resolvedBanner.classList.add("active");
    resolveBtn.style.display = "none";
    reopenBtn.style.display = "inline-block";
    inputArea.classList.add("disabled");
  } else {
    resolvedBanner.classList.remove("active");
    resolveBtn.style.display = "inline-block";
    reopenBtn.style.display = "none";
    inputArea.classList.remove("disabled");
  }
}

resolveBtn.addEventListener("click", function () {
  if (currentEmailKey) {
    db.ref("email-notes/" + currentEmailKey + "/resolved").set(true);
  }
});

reopenBtn.addEventListener("click", function () {
  if (currentEmailKey) {
    db.ref("email-notes/" + currentEmailKey + "/resolved").set(false);
  }
});

// ── Send note ────────────────────────────────────────────
function sendNote() {
  var text = noteInput.value.trim();
  if (!text || !currentEmailKey) return;

  var noteData = {
    author: currentUser,
    text: text,
    timestamp: firebase.database.ServerValue.TIMESTAMP
  };

  notesRef.push(noteData);
  noteInput.value = "";
  noteInput.style.height = "36px";
  closeMentionDropdown();
}

sendBtn.addEventListener("click", sendNote);

noteInput.addEventListener("keydown", function (e) {
  if (mentionActive) {
    var options = mentionDropdown.querySelectorAll(".mention-option");
    if (e.key === "ArrowDown") {
      e.preventDefault();
      selectedMentionIndex = Math.min(selectedMentionIndex + 1, options.length - 1);
      updateMentionSelection(options);
    } else if (e.key === "ArrowUp") {
      e.preventDefault();
      selectedMentionIndex = Math.max(selectedMentionIndex - 1, 0);
      updateMentionSelection(options);
    } else if (e.key === "Enter" || e.key === "Tab") {
      e.preventDefault();
      if (options[selectedMentionIndex]) {
        insertMention(options[selectedMentionIndex].dataset.name);
      }
    } else if (e.key === "Escape") {
      closeMentionDropdown();
    }
    return;
  }

  if (e.key === "Enter" && !e.shiftKey) {
    e.preventDefault();
    sendNote();
  }
});

// ── Auto-resize textarea ─────────────────────────────────
noteInput.addEventListener("input", function () {
  // Auto-resize
  this.style.height = "36px";
  this.style.height = Math.min(this.scrollHeight, 80) + "px";

  // Check for @mention trigger
  checkForMention();
});

// ── @Mention system ──────────────────────────────────────
function checkForMention() {
  var val = noteInput.value;
  var cursorPos = noteInput.selectionStart;

  // Look backwards from cursor for @
  var textBefore = val.substring(0, cursorPos);
  var atIndex = textBefore.lastIndexOf("@");

  if (atIndex === -1 || (atIndex > 0 && textBefore[atIndex - 1] !== " " && textBefore[atIndex - 1] !== "\n")) {
    closeMentionDropdown();
    return;
  }

  var query = textBefore.substring(atIndex + 1);

  // If there's a space after the @query, close dropdown
  if (query.indexOf(" ") !== -1) {
    closeMentionDropdown();
    return;
  }

  mentionFilter = query.toUpperCase();
  mentionStartPos = atIndex;
  mentionActive = true;
  selectedMentionIndex = 0;

  // Filter team members
  var filtered = TEAM_MEMBERS.filter(function (m) {
    return m.toUpperCase().indexOf(mentionFilter) === 0;
  });

  if (filtered.length === 0) {
    closeMentionDropdown();
    return;
  }

  // Build dropdown
  mentionDropdown.innerHTML = "";
  for (var i = 0; i < filtered.length; i++) {
    var opt = document.createElement("div");
    opt.className = "mention-option" + (i === 0 ? " selected" : "");
    opt.textContent = "@" + filtered[i];
    opt.dataset.name = filtered[i];
    opt.addEventListener("mousedown", function (e) {
      e.preventDefault();
      insertMention(this.dataset.name);
    });
    mentionDropdown.appendChild(opt);
  }

  mentionDropdown.classList.add("active");
}

function insertMention(name) {
  var val = noteInput.value;
  var cursorPos = noteInput.selectionStart;
  var before = val.substring(0, mentionStartPos);
  var after = val.substring(cursorPos);
  noteInput.value = before + "@" + name + " " + after;
  var newPos = mentionStartPos + name.length + 2;
  noteInput.selectionStart = newPos;
  noteInput.selectionEnd = newPos;
  noteInput.focus();
  closeMentionDropdown();
}

function updateMentionSelection(options) {
  for (var i = 0; i < options.length; i++) {
    options[i].classList.toggle("selected", i === selectedMentionIndex);
  }
}

function closeMentionDropdown() {
  mentionActive = false;
  mentionDropdown.classList.remove("active");
  mentionDropdown.innerHTML = "";
}

// Close mention dropdown when clicking outside
document.addEventListener("click", function (e) {
  if (!mentionDropdown.contains(e.target) && e.target !== noteInput) {
    closeMentionDropdown();
  }
});
