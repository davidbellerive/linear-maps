export function escapeXml(value: string): string {
  return value.replace(/[&<>"']/g, (character) => ({
    '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&apos;',
  })[character] ?? character);
}

export function formatNumber(value: number): string {
  if (!Number.isFinite(value)) throw new Error(`Cannot serialize non-finite SVG coordinate ${value}`);
  const rounded = Math.round(value * 100) / 100;
  return Object.is(rounded, -0) ? '0' : String(rounded);
}

export function safeFileName(value: string): string {
  const result = value.replace(/[\\/:*?"<>|\u0000-\u001f]/g, '_').replace(/\s+/g, ' ').replace(/[. ]+$/g, '').trim();
  if (!result) throw new Error(`Cannot derive a filename from '${value}'`);
  return result;
}
