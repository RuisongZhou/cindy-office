'use strict';

const SYNC_DISPLAY_CONTROLS = /[\u0000-\u001f\u007f-\u009f\u200e\u200f\u202a-\u202e\u2066-\u2069]/u;

function cleanSyncDeviceName(value, fallback) {
  if (typeof value !== 'string') return fallback;
  const clean = value.replace(new RegExp(SYNC_DISPLAY_CONTROLS, 'gu'), '').replace(/\s+/gu, ' ').trim();
  return Array.from(clean).slice(0, 48).join('').trimEnd() || fallback;
}

/** Include only a relative, displayable path. Never try to repair an unsafe path. */
function relativeSyncPath(value) {
  if (typeof value !== 'string' || SYNC_DISPLAY_CONTROLS.test(value)) return undefined;
  const display = value.trim().replace(/\\/g, '/');
  if (/^[~/]|^[a-z]:/i.test(display) || display.split('/').includes('..')) return undefined;
  return display;
}
