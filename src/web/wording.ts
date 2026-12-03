/**
 * Wording that differs between the web app (files go to a server) and the desktop app
 * (everything stays on this computer). Pure, so it is unit-tested under Node.
 */
export interface Wording {
  storageAssurance(ttlMinutes: number): string;
  uploadTitle: string;
  uploadStep: string;
  downloadLabel(size: string): string;
  expiry(time: string): string;
  historyGone: string;
  historyNote: string;
}

export const WEB_WORDING: Wording = {
  storageAssurance: (ttl) => `Files are deleted from the server ${ttl} minutes after processing.`,
  uploadTitle: 'Uploading',
  uploadStep: 'Sending the file to the server',
  downloadLabel: (size) => `Download ${size}`,
  expiry: (time) => `The download is available until ${time}. After that the files are deleted from the server.`,
  historyGone: 'Deleted from server',
  historyNote: 'Files you debloat appear here. History is stored only in this browser.',
};

export const DESKTOP_WORDING: Wording = {
  storageAssurance: (ttl) => `Your files stay on this computer. Temporary copies are deleted ${ttl} minutes after processing, or when you close the app.`,
  uploadTitle: 'Opening the file',
  uploadStep: 'Copying the file for processing',
  downloadLabel: (size) => `Save copy (${size})`,
  expiry: (time) => `Save your copy before ${time}. After that, or when you close the app, the temporary copy is deleted.`,
  historyGone: 'No longer available',
  historyNote: 'Files you debloat appear here. History is stored only on this computer.',
};

let current: Wording = WEB_WORDING;

export function useWording(desktop: boolean): Wording {
  current = desktop ? DESKTOP_WORDING : WEB_WORDING;
  return current;
}

export function wording(): Wording {
  return current;
}
