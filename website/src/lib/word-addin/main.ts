/// <reference types="office-js" />

import { BridgeConnection, DEFAULT_PORT, type BridgeState } from './bridge';
import { documentInfo } from './rpc';

const fr = (Office.context?.displayLanguage ?? navigator.language).toLowerCase().startsWith('fr');
const t = fr
  ? {
      connecting: 'Connexion au bridge local…',
      connected: 'Connecté : les modifications de docx-mcp s’affichent en direct.',
      disconnected: 'En attente de docx-mcp : le bridge local démarre dès que docx-mcp ouvre ce document (word_open). Sans l’installateur, lancez « docx-word-bridge cert install » une fois.',
      unsupported: 'Cette version de Word ne prend pas en charge WordApi 1.3.',
      unsaved: 'Enregistrez d’abord le document : docx-mcp le retrouve par son chemin.',
    }
  : {
      connecting: 'Connecting to the local bridge…',
      connected: 'Connected: docx-mcp edits show up live.',
      disconnected: 'Waiting for docx-mcp: the local bridge starts when docx-mcp opens this document (word_open). Without the installer, run “docx-word-bridge cert install” once.',
      unsupported: 'This version of Word does not support WordApi 1.3.',
      unsaved: 'Save the document first: docx-mcp finds it by its path.',
    };

const $ = (id: string) => document.getElementById(id)!;

function setState(state: BridgeState | 'unsupported' | 'unsaved'): void {
  $('state').dataset.state = state;
  $('state-text').textContent = t[state];
}

function log(line: string): void {
  const list = $('log');
  const item = document.createElement('li');
  item.textContent = `${new Date().toLocaleTimeString()}  ${line}`;
  list.prepend(item);
  while (list.children.length > 50) list.lastElementChild!.remove();
}

function port(): number {
  const fromQuery = Number(new URLSearchParams(location.search).get('port'));
  return Number.isInteger(fromQuery) && fromQuery > 0 ? fromQuery : DEFAULT_PORT;
}

Office.onReady((info) => {
  if (info.host !== Office.HostType.Word) return;
  if (!Office.context.requirements.isSetSupported('WordApi', '1.3')) {
    setState('unsupported');
    return;
  }

  let doc = documentInfo();
  $('doc').textContent = doc.name || '—';

  const connection = new BridgeConnection(port(), doc, {
    state: (state) => setState(doc.url ? state : 'unsaved'),
    call: (method, ok, ms, detail) =>
      log(`${ok ? '✓' : '✗'} ${method} (${Math.round(ms)} ms)${detail ? ` — ${detail}` : ''}`),
  });
  connection.start();

  // Detect "Save as": the bridge routes calls by path.
  setInterval(() => {
    const now = documentInfo();
    if (now.url !== doc.url) {
      doc = now;
      $('doc').textContent = doc.name || '—';
      connection.updateDocument(doc);
    }
  }, 3000);
});
