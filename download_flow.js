export function shouldStartInitialCapture(kind) {
  return kind !== 'spreadsheet';
}

export async function resolveInitialFileUrl(kind, capturePromise) {
  if (kind === 'spreadsheet') return null;
  return await capturePromise;
}
