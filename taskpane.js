const STORAGE_KEY = "summon-signoff-state-v1";
let signoffs = [];
let current = "";
let outlookReady = false;

function shuffle(items) {
  const a = items.slice();
  for (let i = a.length - 1; i > 0; i--) {
    const j = Math.floor(Math.random() * (i + 1));
    [a[i], a[j]] = [a[j], a[i]];
  }
  return a;
}
function loadState() {
  try { return JSON.parse(localStorage.getItem(STORAGE_KEY) || "{}"); }
  catch { return {}; }
}
function saveState(state) {
  try { localStorage.setItem(STORAGE_KEY, JSON.stringify(state)); } catch {}
}
function nextSignoff() {
  const state = loadState();
  let bag = Array.isArray(state.bag) ? state.bag.filter(x => signoffs.includes(x)) : [];
  if (!bag.length) {
    bag = shuffle(signoffs);
    if (bag.length > 1 && bag[0] === state.last) {
      [bag[0], bag[1]] = [bag[1], bag[0]];
    }
  }
  current = bag.shift();
  saveState({ bag, last: current });
  document.getElementById("signoff").textContent = current;
  document.getElementById("insert").disabled = !outlookReady;
  document.getElementById("another").disabled = false;
}
function setStatus(message) {
  document.getElementById("status").textContent = message;
}
function insertIntoEmail() {
  if (!outlookReady || !current) return;
  const item = Office.context.mailbox.item;
  if (!item || !item.body || !item.body.setSelectedDataAsync) {
    setStatus("Open a message in compose mode to insert a sign-off.");
    return;
  }
  item.body.setSelectedDataAsync("\n\n" + current, { coercionType: Office.CoercionType.Text }, result => {
    if (result.status === Office.AsyncResultStatus.Succeeded) {
      setStatus("Inserted. May your inbox remain ecologically balanced.");
    } else {
      setStatus("Couldn't insert here. Click in the message body and try again.");
    }
  });
}
document.getElementById("another").addEventListener("click", nextSignoff);
document.getElementById("insert").addEventListener("click", insertIntoEmail);

fetch("signoffs.json").then(r => r.json()).then(data => {
  signoffs = data;
  document.getElementById("count").textContent = `${signoffs.length} sign-offs in the current collection.`;
  nextSignoff();
}).catch(() => setStatus("Couldn't load signoffs.json. Check that all project files were published together."));

if (window.Office) {
  Office.onReady(info => {
    if (info.host === Office.HostType.Outlook) {
      outlookReady = true;
      document.getElementById("insert").disabled = !current;
      setStatus("Ready. Click in your email body, then summon your sign-off.");
    } else {
      setStatus("Open this add-in from Outlook to insert a sign-off.");
    }
  });
} else {
  setStatus("Preview mode: open this page through Outlook to enable insertion.");
}
