/**
 * Two editors of one document side by side (`/collab.html`, dev server only, 22.11): each has the
 * `collab` plugin, an in-memory authority (`@folijs/collab`) orders their steps, and every message
 * waits a random time up to the delay chosen, so they arrive late and out of order. The same loop
 * an app runs over WebSocket (`examples/collab`). A .docx opened starts the session again from it,
 * its images in the document (46.4): both see them, though only its package had them.
 */
import { type Authority, createAuthority } from "@folijs/collab";
import {
  collab,
  createDocument,
  createEditor,
  type Editor,
  type FoliDocument,
  getVersion,
  presenceMessage,
  receivePresence,
  receiveTransaction,
  Step,
  type StepJSON,
  sendableSteps,
} from "@folijs/core";
import { exportDocx } from "@folijs/docx";
import { EditorView } from "@folijs/view";
import { openDocx } from "./keep.js";

const SAMPLE = createDocument({
  type: "doc",
  content: [{ type: "paragraph", content: [{ type: "text", text: "Type in both editors." }] }],
});
let authority: Authority;
const delay = document.getElementById("delay") as HTMLInputElement;
const later = (f: () => void) => setTimeout(f, Math.random() * Number(delay.value));

interface Broadcast {
  version: number;
  steps: StepJSON[];
  clientIDs: (string | number)[];
}

const clients: {
  editor: Editor;
  view: EditorView;
  inbox: (message: Broadcast) => void;
  id: number;
  name: string;
  color: string;
}[] = [];

function client(id: number, name: string, color: string, host: HTMLElement): void {
  const orders = authority;
  const editor = createEditor({
    document: orders.snapshot().document,
    author: name,
    plugins: [collab({ clientID: id })],
  });
  const view = new EditorView(host, editor);
  const early = new Map<number, Broadcast>();
  let inFlight = false;
  const send = () => {
    const sendable = sendableSteps(editor.state);
    if (!sendable || inFlight) return;
    inFlight = true;
    const message = {
      version: sendable.version,
      clientID: id,
      steps: sendable.steps.map((s) => s.toJSON()),
    };
    later(() => {
      if (orders !== authority) return; // another document opened meanwhile
      const result = orders.receive(JSON.stringify(message));
      inFlight = false;
      if (result.ok) for (const c of [...clients]) later(() => c.inbox(result.broadcast));
      // Stale: sent again once what was missed is in; any other reason would come again.
      else if (result.reason === "stale") later(send);
    });
  };
  const presence = () => {
    const message = presenceMessage(editor.state, { name, color });
    for (const c of clients)
      if (c.editor !== editor)
        later(() => c.editor.dispatch(receivePresence(c.editor.state, message)));
  };
  const inbox = (message: Broadcast) => {
    early.set(message.version, message);
    for (
      let next = early.get(getVersion(editor.state));
      next;
      next = early.get(getVersion(editor.state))
    ) {
      early.delete(next.version);
      const steps = next.steps.map((json) => Step.fromJSON(editor.state.schema, json));
      editor.dispatch(receiveTransaction(editor.state, steps, next.clientIDs));
    }
    send();
    presence();
  };
  let selection = editor.state.selection;
  editor.subscribe((state) => {
    send();
    if (!state.selection.eq(selection)) {
      selection = state.selection;
      presence();
    }
  });
  clients.push({ editor, view, inbox, id, name, color });
}

/** A new session of `document`, with both editors on it. */
function start(document: FoliDocument): void {
  for (const { view } of clients.splice(0)) view.destroy();
  authority = createAuthority({ document });
  client(1, "Ann", "#c2410c", window.document.getElementById("ann") as HTMLElement);
  client(2, "Bob", "#1d4ed8", window.document.getElementById("bob") as HTMLElement);
}
start(SAMPLE);

const notice = document.getElementById("images") as HTMLOutputElement;
async function open(bytes: Uint8Array): Promise<void> {
  const opened = await openDocx(bytes);
  start(opened.document);
  notice.textContent = opened.notice;
}
(document.getElementById("file") as HTMLInputElement).addEventListener("change", async (event) => {
  const file = (event.target as HTMLInputElement).files?.[0];
  if (!file) return;
  try {
    await open(new Uint8Array(await file.arrayBuffer()));
  } catch (error) {
    alert(`Could not open ${file.name}: ${(error as Error).message}`);
  }
});

declare global {
  interface Window {
    /** For the e2e tests. */
    foliCollab: {
      editors(): Editor[];
      /** The .docx client `index` would save (base64): it has no package, only the document. */
      saveDocx(index: number): Promise<string>;
    };
  }
}
window.foliCollab = {
  editors: () => clients.map((c) => c.editor),
  saveDocx: async (index) => {
    const bytes = await exportDocx((clients[index] as (typeof clients)[0]).editor.getDocument());
    let text = "";
    for (const byte of bytes) text += String.fromCharCode(byte);
    return btoa(text);
  },
};
