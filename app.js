/* Shared mailbox read tracker. The log is stored on the mail item itself
   (add-in custom properties), so no database is needed. */

// Your shared mailbox. Leave "" to track every shared mailbox the user can open.
const SHARED_MAILBOX = "info@example.com";
const DELAY_MS = 3000;   // a mail must stay selected this long to count
const KEY = "readers";
const MAX_CHARS = 2400;  // Outlook allows about 2500 characters per item

let current = 0;         // changes whenever another mail is selected
let timer = null;

Office.onReady(() => {
  Office.context.mailbox.addHandlerAsync(Office.EventType.ItemChanged, onItem, (r) => {
    if (r.status !== Office.AsyncResultStatus.Succeeded)
      status("Could not follow mail selection: " + r.error.message);
  });
  onItem();
});

function onItem() {
  const seq = ++current;
  clearTimeout(timer);
  render([]);
  const item = Office.context.mailbox.item;
  if (!item) return status("Select one mail.");
  if (!item.getSharedPropertiesAsync) return status("This mail is not in a shared mailbox.");

  item.getSharedPropertiesAsync((r) => {
    if (seq !== current) return;
    if (r.status !== Office.AsyncResultStatus.Succeeded)
      return status("This mail is not in a shared mailbox.");
    const owner = r.value.owner.toLowerCase();
    if (SHARED_MAILBOX && owner !== SHARED_MAILBOX.toLowerCase())
      return status("Not tracked. This mailbox is: " + owner);

    const me = Office.context.mailbox.userProfile;
    const myAddress = me.emailAddress.toLowerCase();
    load(item, seq, (props) => {
      render(read(props));
      if (myAddress === owner)
        return status("Not recorded: Outlook reports you as the shared mailbox. Open it inside your own account.");
      if (read(props).some((x) => x.e === myAddress)) return status("Your open is already recorded.");
      status("Recording in a few seconds...");
      timer = setTimeout(() => record(item, seq, myAddress, me.displayName), DELAY_MS);
    });
  });
}

function record(item, seq, address, name) {
  if (seq !== current) return;
  // Load again so that entries saved by colleagues in the meantime are kept.
  load(item, seq, (props) => {
    const list = read(props);
    if (!list.some((x) => x.e === address)) {
      list.push({ e: address, n: name, t: new Date().toISOString() });
    }
    if (JSON.stringify(list).length > MAX_CHARS) return status("The log for this mail is full.");
    props.set(KEY, list);
    props.saveAsync((r) => {
      if (seq !== current) return;
      if (r.status !== Office.AsyncResultStatus.Succeeded)
        return status("Could not save: " + r.error.message);
      render(list);
      status("Your open is recorded.");
    });
  });
}

function load(item, seq, done) {
  item.loadCustomPropertiesAsync((r) => {
    if (seq !== current) return;
    if (r.status !== Office.AsyncResultStatus.Succeeded)
      return status("Could not read the log: " + r.error.message);
    done(r.value);
  });
}

function read(props) {
  const v = props.get(KEY);
  return Array.isArray(v) ? v : [];
}

function status(text) {
  document.getElementById("status").textContent = text;
}

function render(list) {
  showBar(list);
  const ul = document.getElementById("readers");
  ul.textContent = "";
  for (const x of list) {
    const li = document.createElement("li");
    li.textContent = x.n + " - " + new Date(x.t).toLocaleString();
    li.title = x.e;
    ul.appendChild(li);
  }
}

// Shows the names in a bar in the mail header.
function showBar(list) {
  const item = Office.context.mailbox.item;
  if (!item || !list.length) return;
  let text = "Opened by: " + list.map((x) => x.n).join(", ");
  if (text.length > 150) text = text.slice(0, 147) + "...";
  item.notificationMessages.replaceAsync("readers", {
    type: Office.MailboxEnums.ItemNotificationMessageType.InformationalMessage,
    message: text,
    icon: "i16",
    persistent: false
  });
}
