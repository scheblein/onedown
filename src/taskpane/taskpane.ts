import {
  looksLikeMarkdown,
  markdownToOneNoteHtml,
} from '../lib/markdownToOneNote';
import type { IndentedLineFallback } from '../lib/oneNoteToMarkdown';
import { SAMPLE_MARKDOWN } from '../services/mockOneNoteService';
import {
  convertPageMarkdownInPlace,
  insertMarkdownToOneNote,
  isRunningInOneNote,
  readActivePageSnapshot,
  type InPlaceConvertScope,
  type InsertTarget,
} from '../services/oneNoteService';

type StatusKind = 'info' | 'ok' | 'warn' | 'error';

function byId<T extends HTMLElement>(id: string): T {
  const el = document.getElementById(id);
  if (!el) throw new Error(`Missing required element #${id}`);
  return el as T;
}

function waitForOfficeReady(timeoutMs = 1500): Promise<boolean> {
  return new Promise((resolve) => {
    let settled = false;
    const finish = (inOneNote: boolean) => {
      if (settled) return;
      settled = true;
      resolve(inOneNote);
    };

    const timer = window.setTimeout(() => {
      finish(isRunningInOneNote());
    }, timeoutMs);

    try {
      if (typeof Office !== 'undefined' && typeof Office.onReady === 'function') {
        Office.onReady(() => {
          window.clearTimeout(timer);
          finish(isRunningInOneNote());
        });
      } else {
        window.clearTimeout(timer);
        finish(false);
      }
    } catch {
      window.clearTimeout(timer);
      finish(false);
    }
  });
}

function formatStats(text: string): string {
  const chars = text.length;
  const lines = text ? text.split(/\r?\n/).length : 0;
  return `${lines} line${lines === 1 ? '' : 's'} · ${chars} char${chars === 1 ? '' : 's'}`;
}

async function copyTextToClipboard(text: string): Promise<boolean> {
  if (navigator.clipboard?.writeText) {
    try {
      await navigator.clipboard.writeText(text);
      return true;
    } catch {
      // Fall through to execCommand fallback (common inside Office webviews)
    }
  }
  const helper = document.createElement('textarea');
  helper.value = text;
  helper.style.position = 'fixed';
  helper.style.opacity = '0';
  document.body.appendChild(helper);
  helper.select();
  try {
    return document.execCommand('copy');
  } finally {
    document.body.removeChild(helper);
  }
}

function slugifyFilename(markdown: string): string {
  const headingMatch = markdown.match(/^#\s+(.+)$/m);
  const raw = headingMatch ? headingMatch[1] : 'onenote-page';
  const slug = raw
    .toLowerCase()
    .replace(/[^a-z0-9]+/g, '-')
    .replace(/^-+|-+$/g, '')
    .slice(0, 60);
  return `${slug || 'onenote-page'}.md`;
}

function initUI(): void {
  const hostBadge = byId<HTMLSpanElement>('host-badge');
  const statusBar = byId<HTMLElement>('status-bar');
  const appVersionEl = byId<HTMLSpanElement>('app-version');
  appVersionEl.textContent =
    typeof __APP_VERSION__ !== 'undefined' ? `v${__APP_VERSION__}` : 'v1.0.0';

  // Tabs
  const tabMdToOn = byId<HTMLButtonElement>('tab-md-to-on');
  const tabOnToMd = byId<HTMLButtonElement>('tab-on-to-md');
  const panelMdToOn = byId<HTMLElement>('panel-md-to-on');
  const panelOnToMd = byId<HTMLElement>('panel-on-to-md');

  // MD -> OneNote controls
  const inplaceScope = byId<HTMLSelectElement>('inplace-scope');
  const btnConvertInPlace = byId<HTMLButtonElement>('btn-convert-inplace');
  const modeEdit = byId<HTMLButtonElement>('mode-edit');
  const modePreview = byId<HTMLButtonElement>('mode-preview');
  const btnSample = byId<HTMLButtonElement>('btn-sample');
  const btnClear = byId<HTMLButtonElement>('btn-clear');
  const chkAutoPaste = byId<HTMLInputElement>('chk-auto-paste');
  const mdInput = byId<HTMLTextAreaElement>('md-input');
  const mdPreview = byId<HTMLDivElement>('md-preview');
  const mdInputStats = byId<HTMLSpanElement>('md-input-stats');
  const mdDetectHint = byId<HTMLSpanElement>('md-detect-hint');
  const insertTarget = byId<HTMLSelectElement>('insert-target');
  const chkExtractTitle = byId<HTMLInputElement>('chk-extract-title');
  const chkNativeStyling = byId<HTMLInputElement>('chk-native-styling');
  const btnInsert = byId<HTMLButtonElement>('btn-insert');

  // OneNote -> MD controls
  const btnPull = byId<HTMLButtonElement>('btn-pull');
  const chkIncludeTitle = byId<HTMLInputElement>('chk-include-title');
  const chkEmbedImages = byId<HTMLInputElement>('chk-embed-images');
  const indentedFallbackSelect = byId<HTMLSelectElement>('indented-fallback');
  const mdOutput = byId<HTMLTextAreaElement>('md-output');
  const mdOutputStats = byId<HTMLSpanElement>('md-output-stats');
  const btnClearOutput = byId<HTMLButtonElement>('btn-clear-output');
  const btnCopy = byId<HTMLButtonElement>('btn-copy');
  const btnDownload = byId<HTMLButtonElement>('btn-download');
  const btnSendToEditor = byId<HTMLButtonElement>('btn-send-to-editor');

  const setStatus = (message: string, kind: StatusKind = 'info') => {
    statusBar.textContent = message;
    statusBar.title = message;
    statusBar.className = `status-bar status-${kind}`;
  };

  const setBusy = (button: HTMLButtonElement, busy: boolean, label?: string) => {
    if (busy) {
      button.dataset.origLabel = button.textContent ?? '';
      button.disabled = true;
      if (label) button.textContent = label;
    } else {
      button.disabled = false;
      if (button.dataset.origLabel) {
        button.textContent = button.dataset.origLabel;
      }
    }
  };

  const updateInputMeta = () => {
    const val = mdInput.value;
    mdInputStats.textContent = formatStats(val);
    mdDetectHint.textContent =
      val.trim() && looksLikeMarkdown(val) ? 'Markdown detected' : '';
  };

  const renderPreview = () => {
    const result = markdownToOneNoteHtml(mdInput.value, {
      extractTitle: chkExtractTitle.checked,
    });
    const parts: string[] = [];
    if (result.title) {
      const titleEl = document.createElement('h1');
      titleEl.textContent = result.title;
      mdPreview.innerHTML = '';
      mdPreview.appendChild(titleEl);
      const bodyWrapper = document.createElement('div');
      bodyWrapper.innerHTML = result.html || '<p><em>(empty body)</em></p>';
      mdPreview.appendChild(bodyWrapper);
      return;
    }
    parts.push(
      result.html ||
        '<p><em>Paste Markdown here (Ctrl/Cmd+V) or switch to Edit.</em></p>'
    );
    mdPreview.innerHTML = parts.join('');
  };

  const switchMainTab = (tab: 'md-to-on' | 'on-to-md') => {
    const toOneNote = tab === 'md-to-on';
    tabMdToOn.classList.toggle('active', toOneNote);
    tabMdToOn.setAttribute('aria-selected', String(toOneNote));
    panelMdToOn.classList.toggle('hidden', !toOneNote);

    tabOnToMd.classList.toggle('active', !toOneNote);
    tabOnToMd.setAttribute('aria-selected', String(!toOneNote));
    panelOnToMd.classList.toggle('hidden', toOneNote);
  };

  const switchEditorMode = (mode: 'edit' | 'preview') => {
    const isEdit = mode === 'edit';
    modeEdit.classList.toggle('active', isEdit);
    modeEdit.setAttribute('aria-selected', String(isEdit));
    mdInput.classList.toggle('hidden', !isEdit);

    modePreview.classList.toggle('active', !isEdit);
    modePreview.setAttribute('aria-selected', String(!isEdit));
    mdPreview.classList.toggle('hidden', isEdit);
    if (!isEdit) {
      renderPreview();
    }
  };

  const runInsert = async (markdown: string) => {
    if (!markdown.trim()) {
      setStatus('Enter or paste some Markdown first.', 'warn');
      return;
    }
    setBusy(btnInsert, true, 'Inserting…');
    try {
      const result = await insertMarkdownToOneNote(markdown, {
        target: insertTarget.value as InsertTarget,
        extractTitle: chkExtractTitle.checked,
        applyNativeStyling: chkNativeStyling.checked,
      });
      if (result.demoMode) {
        switchEditorMode('preview');
        setStatus(
          'Demo mode: showing converted OneNote HTML in Preview.',
          'warn'
        );
      } else {
        const titleSuffix = result.title ? ` (title: "${result.title}")` : '';
        setStatus(`Inserted Markdown into OneNote${titleSuffix}.`, 'ok');
      }
    } catch (err) {
      const message = err instanceof Error ? err.message : String(err);
      setStatus(`Insert failed: ${message}`, 'error');
    } finally {
      setBusy(btnInsert, false);
    }
  };

  // Event wiring
  tabMdToOn.addEventListener('click', () => switchMainTab('md-to-on'));
  tabOnToMd.addEventListener('click', () => switchMainTab('on-to-md'));
  modeEdit.addEventListener('click', () => switchEditorMode('edit'));
  modePreview.addEventListener('click', () => switchEditorMode('preview'));

  mdInput.addEventListener('input', updateInputMeta);
  chkExtractTitle.addEventListener('change', () => {
    if (!mdPreview.classList.contains('hidden')) renderPreview();
  });

  const handlePasteInMdTab = (event: ClipboardEvent) => {
    // Only handle when MD -> OneNote tab is visible
    if (panelMdToOn.classList.contains('hidden')) return;
    const target = event.target as HTMLElement | null;
    if (
      target &&
      (target === mdInput ||
        target === mdOutput ||
        ['INPUT', 'TEXTAREA', 'SELECT'].includes(target.tagName))
    ) {
      return;
    }
    const pasted = event.clipboardData?.getData('text/plain');
    if (!pasted || !pasted.trim()) return;
    event.preventDefault();
    mdInput.value = pasted;
    updateInputMeta();
    if (!mdPreview.classList.contains('hidden')) {
      renderPreview();
    }
    if (chkAutoPaste.checked) {
      void runInsert(pasted);
    } else {
      setStatus('Pasted Markdown into Preview.', 'ok');
    }
  };

  mdPreview.addEventListener('paste', handlePasteInMdTab);
  document.addEventListener('paste', handlePasteInMdTab);

  // Auto-insert immediately on paste when toggled on
  mdInput.addEventListener('paste', (event) => {
    if (!chkAutoPaste.checked) return;
    const pasted = event.clipboardData?.getData('text/plain');
    if (!pasted || !pasted.trim()) return;
    // Allow textarea value to update first, then run insert
    window.setTimeout(() => {
      updateInputMeta();
      void runInsert(pasted);
    }, 0);
  });

  btnSample.addEventListener('click', () => {
    mdInput.value = SAMPLE_MARKDOWN;
    updateInputMeta();
    if (!mdPreview.classList.contains('hidden')) renderPreview();
    setStatus('Loaded sample Markdown.', 'info');
  });

  btnClear.addEventListener('click', () => {
    mdInput.value = '';
    updateInputMeta();
    if (!mdPreview.classList.contains('hidden')) renderPreview();
    setStatus('Editor cleared.', 'info');
  });

  btnInsert.addEventListener('click', () => {
    void runInsert(mdInput.value);
  });

  btnConvertInPlace.addEventListener('click', async () => {
    setBusy(btnConvertInPlace, true, 'Converting…');
    try {
      const result = await convertPageMarkdownInPlace({
        scope: inplaceScope.value as InPlaceConvertScope,
        applyNativeStyling: chkNativeStyling.checked,
      });
      if (result.demoMode) {
        setStatus(result.message, 'warn');
      } else if (result.convertedOutlines === 0) {
        setStatus(result.message, 'info');
      } else {
        setStatus(result.message, 'ok');
      }
    } catch (err) {
      const message = err instanceof Error ? err.message : String(err);
      setStatus(`In-place conversion failed: ${message}`, 'error');
    } finally {
      setBusy(btnConvertInPlace, false);
    }
  });

  btnPull.addEventListener('click', async () => {
    setBusy(btnPull, true, 'Reading page…');
    try {
      const result = await readActivePageSnapshot({
        includeTitle: chkIncludeTitle.checked,
        embedImages: chkEmbedImages.checked,
        indentedFallback: indentedFallbackSelect.value as IndentedLineFallback,
      });
      mdOutput.value = result.markdown;
      mdOutputStats.textContent = formatStats(result.markdown);
      if (result.demoMode) {
        setStatus('Demo mode: loaded sample OneNote page as Markdown.', 'warn');
      } else if (!result.markdown.trim()) {
        setStatus('Active OneNote page appears to be empty.', 'info');
      } else {
        setStatus('Converted active OneNote page to Markdown.', 'ok');
      }
    } catch (err) {
      const message = err instanceof Error ? err.message : String(err);
      setStatus(`Export failed: ${message}`, 'error');
    } finally {
      setBusy(btnPull, false);
    }
  });

  btnClearOutput.addEventListener('click', () => {
    mdOutput.value = '';
    mdOutputStats.textContent = formatStats('');
    setStatus('Exported Markdown cleared.', 'info');
  });

  btnCopy.addEventListener('click', async () => {
    const text = mdOutput.value;
    if (!text) {
      setStatus('Nothing to copy yet.', 'warn');
      return;
    }
    const ok = await copyTextToClipboard(text);
    setStatus(ok ? 'Copied Markdown to clipboard.' : 'Could not copy to clipboard.', ok ? 'ok' : 'error');
  });

  btnDownload.addEventListener('click', () => {
    const text = mdOutput.value;
    if (!text) {
      setStatus('Nothing to download yet.', 'warn');
      return;
    }
    const filename = slugifyFilename(text);
    const blob = new Blob([text], { type: 'text/markdown;charset=utf-8' });
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = filename;
    document.body.appendChild(a);
    a.click();
    document.body.removeChild(a);
    URL.revokeObjectURL(url);
    setStatus(`Downloaded ${filename}.`, 'ok');
  });

  btnSendToEditor.addEventListener('click', () => {
    const text = mdOutput.value;
    if (!text) {
      setStatus('Pull a page first before sending to editor.', 'warn');
      return;
    }
    mdInput.value = text;
    updateInputMeta();
    switchEditorMode('edit');
    switchMainTab('md-to-on');
    setStatus('Loaded exported Markdown into editor.', 'ok');
  });

  // Connect to Office.js host
  void waitForOfficeReady().then((connected) => {
    if (connected) {
      hostBadge.textContent = 'OneNote Connected';
      hostBadge.className = 'badge badge-live';
      setStatus('Connected to OneNote. Ready to convert.', 'ok');
    } else {
      hostBadge.textContent = 'Demo Mode';
      hostBadge.className = 'badge badge-demo';
      setStatus('Running outside OneNote (interactive preview mode).', 'info');
    }
  });

  updateInputMeta();
}

initUI();
