import type { WorkbookData } from '../types';

export interface LocalFolderHandle {
  name: string;
  dirHandle: FileSystemDirectoryHandle;
  activeHtmlHandle?: FileSystemFileHandle;
}

export function getDatedHtmlFileName(date = new Date()): string {
  const yyyy = date.getFullYear();
  const mm = String(date.getMonth() + 1).padStart(2, '0');
  const dd = String(date.getDate()).padStart(2, '0');
  return `FinLedger_${yyyy}-${mm}-${dd}.html`;
}

const HANDLE_DB_NAME = 'FinLedgerHandles';
const HANDLE_STORE = 'handles';

function openHandleDb(): Promise<IDBDatabase> {
  return new Promise((resolve, reject) => {
    const req = indexedDB.open(HANDLE_DB_NAME, 1);
    req.onupgradeneeded = () => {
      if (!req.result.objectStoreNames.contains(HANDLE_STORE)) {
        req.result.createObjectStore(HANDLE_STORE);
      }
    };
    req.onsuccess = () => resolve(req.result);
    req.onerror = () => reject(req.error);
  });
}

async function persistHandle(key: string, handle: FileSystemHandle): Promise<void> {
  try {
    const db = await openHandleDb();
    await new Promise<void>((resolve) => {
      const tx = db.transaction(HANDLE_STORE, 'readwrite');
      tx.objectStore(HANDLE_STORE).put(handle, key);
      tx.oncomplete = () => resolve();
      tx.onerror = () => resolve();
    });
  } catch {
    // Ignore IndexedDB unavailability
  }
}

async function readPersistedHandle<T extends FileSystemHandle>(key: string): Promise<T | null> {
  try {
    const db = await openHandleDb();
    return await new Promise<T | null>((resolve) => {
      const tx = db.transaction(HANDLE_STORE, 'readonly');
      const req = tx.objectStore(HANDLE_STORE).get(key);
      req.onsuccess = () => resolve((req.result as T) || null);
      req.onerror = () => resolve(null);
    });
  } catch {
    return null;
  }
}

export async function ensureReadWritePermission(
  handle: FileSystemHandle,
  requestIfPrompt = false
): Promise<boolean> {
  try {
    const h = handle as unknown as {
      queryPermission?: (opts: { mode: string }) => Promise<string>;
      requestPermission?: (opts: { mode: string }) => Promise<string>;
    };
    if (h.queryPermission) {
      const state = await h.queryPermission({ mode: 'readwrite' });
      if (state === 'granted') return true;
      if (requestIfPrompt && h.requestPermission) {
        const req = await h.requestPermission({ mode: 'readwrite' });
        return req === 'granted';
      }
      return false;
    }
    return true;
  } catch {
    return false;
  }
}

export async function restorePersistedHandles(): Promise<{
  folder: LocalFolderHandle | null;
  activeHtmlHandle: FileSystemFileHandle | null;
}> {
  const dirHandle = await readPersistedHandle<FileSystemDirectoryHandle>('localFolder');
  const htmlHandle = await readPersistedHandle<FileSystemFileHandle>('activeHtml');
  let folder: LocalFolderHandle | null = null;
  if (dirHandle) {
    let activeFromDir: FileSystemFileHandle | undefined;
    try {
      const ok = await ensureReadWritePermission(dirHandle, false);
      if (ok) {
        const dated = getDatedHtmlFileName();
        try {
          activeFromDir = await dirHandle.getFileHandle(dated, { create: false });
        } catch {
          try {
            activeFromDir = await dirHandle.getFileHandle('FinLedger_AllInOne.html', { create: false });
          } catch {
            // Not yet present in directory
          }
        }
      }
    } catch {
      // Ignore
    }
    folder = { name: dirHandle.name, dirHandle, activeHtmlHandle: activeFromDir };
  }
  return {
    folder,
    activeHtmlHandle: htmlHandle || folder?.activeHtmlHandle || null,
  };
}

export function supportsFileSystemAccess(): boolean {
  return typeof window !== 'undefined' && ('showDirectoryPicker' in window || 'showOpenFilePicker' in window);
}

export async function pickLocalFolder(): Promise<LocalFolderHandle> {
  if (typeof window === 'undefined' || !('showDirectoryPicker' in window)) {
    throw new Error('Local folder binding requires Chrome or Edge.');
  }
  const picker = (
    window as unknown as {
      showDirectoryPicker: (opts?: { mode?: string }) => Promise<FileSystemDirectoryHandle>;
    }
  ).showDirectoryPicker;
  const dirHandle = await picker({ mode: 'readwrite' });
  await persistHandle('localFolder', dirHandle);

  let activeHtmlHandle: FileSystemFileHandle | undefined;
  try {
    activeHtmlHandle = await dirHandle.getFileHandle(getDatedHtmlFileName(), { create: false });
    await persistHandle('activeHtml', activeHtmlHandle);
  } catch {
    try {
      activeHtmlHandle = await dirHandle.getFileHandle('FinLedger_AllInOne.html', { create: false });
      await persistHandle('activeHtml', activeHtmlHandle);
    } catch {
      // Will be created in-place on first save
    }
  }

  return { name: dirHandle.name, dirHandle, activeHtmlHandle };
}

export async function pickActiveHtmlFile(): Promise<FileSystemFileHandle> {
  if (typeof window === 'undefined') {
    throw new Error('Browser environment required.');
  }
  if ('showOpenFilePicker' in window) {
    const picker = (
      window as unknown as {
        showOpenFilePicker: (opts?: {
          types?: { description: string; accept: Record<string, string[]> }[];
          multiple?: boolean;
        }) => Promise<FileSystemFileHandle[]>;
      }
    ).showOpenFilePicker;
    const [handle] = await picker({
      multiple: false,
      types: [{ description: 'HTML Application', accept: { 'text/html': ['.html', '.htm'] } }],
    });
    await persistHandle('activeHtml', handle);
    return handle;
  }
  if ('showSaveFilePicker' in window) {
    const saver = (
      window as unknown as {
        showSaveFilePicker: (opts?: {
          suggestedName?: string;
          types?: { description: string; accept: Record<string, string[]> }[];
        }) => Promise<FileSystemFileHandle>;
      }
    ).showSaveFilePicker;
    const handle = await saver({
      suggestedName: getDatedHtmlFileName(),
      types: [{ description: 'HTML Application', accept: { 'text/html': ['.html', '.htm'] } }],
    });
    await persistHandle('activeHtml', handle);
    return handle;
  }
  throw new Error('Direct file binding requires Chrome or Edge.');
}

export async function createOrSaveActiveHtmlHandle(
  suggestedName = getDatedHtmlFileName()
): Promise<FileSystemFileHandle> {
  if (typeof window === 'undefined' || !('showSaveFilePicker' in window)) {
    throw new Error('Direct file picker requires Chrome or Edge.');
  }
  const saver = (
    window as unknown as {
      showSaveFilePicker: (opts?: {
        suggestedName?: string;
        types?: { description: string; accept: Record<string, string[]> }[];
      }) => Promise<FileSystemFileHandle>;
    }
  ).showSaveFilePicker;
  const handle = await saver({
    suggestedName,
    types: [{ description: 'HTML Application', accept: { 'text/html': ['.html', '.htm'] } }],
  });
  await persistHandle('activeHtml', handle);
  return handle;
}

export async function writeHtmlDirectToHandle(
  handle: FileSystemFileHandle,
  htmlContent: string,
  requestPermissionIfNeeded = true
): Promise<string> {
  const granted = await ensureReadWritePermission(handle, requestPermissionIfNeeded);
  if (!granted) {
    throw new Error('Write permission not granted for active HTML file.');
  }
  const writable = await handle.createWritable();
  await writable.write(htmlContent);
  await writable.close();
  return handle.name;
}

export async function writeDatedHtmlToActiveHandle(
  handle: FileSystemFileHandle,
  datedName: string,
  htmlContent: string
): Promise<string> {
  const granted = await ensureReadWritePermission(handle, true);
  if (!granted) {
    throw new Error('Write permission not granted for active HTML file.');
  }
  if (handle.name !== datedName) {
    const movable = handle as unknown as { move?: (newName: string) => Promise<void> };
    if (typeof movable.move === 'function') {
      try {
        await movable.move(datedName);
      } catch {
        // Rename unsupported in this handle context; overwrite active file safely
      }
    }
  }
  return writeHtmlDirectToHandle(handle, htmlContent, true);
}

export async function saveWorkbookToLocalFolder(
  folder: LocalFolderHandle,
  workbook: WorkbookData,
  requestPermissionIfNeeded = false
): Promise<string> {
  const granted = await ensureReadWritePermission(folder.dirHandle, requestPermissionIfNeeded);
  if (!granted) {
    throw new Error('Write permission pending on linked local folder.');
  }
  const fileHandle = await folder.dirHandle.getFileHandle('FinLedger_Workbook_Data.json', { create: true });
  const writable = await fileHandle.createWritable();
  await writable.write(JSON.stringify(workbook, null, 2));
  await writable.close();
  return `${folder.name}/FinLedger_Workbook_Data.json`;
}

export async function savePdfToLocalFolder(
  folder: LocalFolderHandle,
  subFolder: 'Drafts' | 'Queries' | 'Requests',
  fileName: string,
  file: File
): Promise<string> {
  const granted = await ensureReadWritePermission(folder.dirHandle, true);
  if (!granted) {
    throw new Error('Folder write permission denied.');
  }
  const pdfRoot = await folder.dirHandle.getDirectoryHandle('PDFs', { create: true });
  const targetDir = await pdfRoot.getDirectoryHandle(subFolder, { create: true });
  const safeName = fileName.replace(/[^a-zA-Z0-9._-]/g, '_');
  const fileHandle = await targetDir.getFileHandle(safeName, { create: true });
  const writable = await fileHandle.createWritable();
  await writable.write(await file.arrayBuffer());
  await writable.close();
  return `${folder.name}/PDFs/${subFolder}/${safeName}`;
}

export async function saveHtmlFileToLocalFolder(
  folder: LocalFolderHandle,
  fileName: string,
  htmlContent: string,
  requestPermissionIfNeeded = true
): Promise<string> {
  const granted = await ensureReadWritePermission(folder.dirHandle, requestPermissionIfNeeded);
  if (!granted) {
    throw new Error('Folder write permission pending.');
  }
  const fileHandle =
    fileName.startsWith('FinLedger_')
      ? await folder.dirHandle.getFileHandle(fileName, { create: true })
      : folder.activeHtmlHandle ||
        (await folder.dirHandle.getFileHandle(fileName, { create: true }));
  await persistHandle('activeHtml', fileHandle);
  const writable = await fileHandle.createWritable();
  await writable.write(htmlContent);
  await writable.close();
  return `${folder.name}/${fileHandle.name}`;
}

export function exportTableToCsv(filename: string, headers: string[], rows: (string | number)[][]) {
  const escapeCell = (val: string | number) => {
    const str = String(val ?? '');
    if (str.includes(',') || str.includes('"') || str.includes('\n')) {
      return `"${str.replace(/"/g, '""')}"`;
    }
    return str;
  };
  const csv = [headers.map(escapeCell).join(','), ...rows.map((r) => r.map(escapeCell).join(','))].join('\r\n');
  const blob = new Blob(['\uFEFF' + csv], { type: 'text/csv;charset=utf-8;' });
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = filename;
  document.body.appendChild(a);
  a.click();
  document.body.removeChild(a);
  URL.revokeObjectURL(url);
}
