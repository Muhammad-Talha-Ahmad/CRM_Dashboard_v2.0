import { normalizeData } from './utils.js';

const APPS_SCRIPT_URL = (import.meta.env.VITE_APPS_SCRIPT_URL || '').trim();
const TOKEN = (import.meta.env.VITE_APPS_SCRIPT_TOKEN || '').trim();

export function isSheetsConfigured() {
  return Boolean(APPS_SCRIPT_URL && TOKEN);
}

function requireConfig() {
  if (!isSheetsConfigured()) throw new Error('Google Sheets config missing. .env me VITE_APPS_SCRIPT_URL aur VITE_APPS_SCRIPT_TOKEN add karo.');
}

function urlWithParams(params) {
  const url = new URL(APPS_SCRIPT_URL);
  Object.entries(params).forEach(([key, value]) => {
    if (value !== undefined && value !== null) url.searchParams.set(key, value);
  });
  return url.toString();
}

function jsonp(params) {
  requireConfig();
  return new Promise((resolve, reject) => {
    const callbackName = `bd_jsonp_${Date.now()}_${Math.random().toString(36).slice(2)}`;
    const script = document.createElement('script');
    const cleanup = () => {
      script.remove();
      delete window[callbackName];
    };
    const timer = window.setTimeout(() => {
      cleanup();
      reject(new Error('Google Sheets request timed out. Apps Script deployment URL/token check karo.'));
    }, 25000);
    window[callbackName] = (payload) => {
      window.clearTimeout(timer);
      cleanup();
      if (!payload?.ok) reject(new Error(payload?.error || 'Google Sheets request failed.'));
      else resolve(payload);
    };
    script.onerror = () => {
      window.clearTimeout(timer);
      cleanup();
      reject(new Error('Google Apps Script JSONP request failed. Deployment access/token check karo.'));
    };
    script.src = urlWithParams({ ...params, token: TOKEN, callback: callbackName });
    document.head.appendChild(script);
  });
}

async function postPayload(payload) {
  requireConfig();
  const body = JSON.stringify({ ...payload, token: TOKEN });
  try {
    const response = await fetch(APPS_SCRIPT_URL, {
      method: 'POST',
      headers: { 'Content-Type': 'text/plain;charset=utf-8' },
      body,
      redirect: 'follow',
    });
    const text = await response.text();
    const result = text ? JSON.parse(text) : { ok: response.ok };
    if (!result.ok) throw new Error(result.error || 'Google Sheets write failed.');
    return result;
  } catch (error) {
    await fetch(APPS_SCRIPT_URL, {
      method: 'POST',
      mode: 'no-cors',
      headers: { 'Content-Type': 'text/plain;charset=utf-8' },
      body,
    });
    return { ok: true, message: 'Sent to Google Sheets. Use Sync Now to verify.' };
  }
}

export async function pullFromSheets() {
  const result = await jsonp({ action: 'read' });
  return normalizeData(result.data || {});
}

export async function setupSheets() {
  return jsonp({ action: 'setup' });
}

export async function upsertRow(table, record) {
  return postPayload({ action: 'upsert', table, record });
}

export async function deleteRow(table, id) {
  return postPayload({ action: 'delete', table, id });
}

export async function replaceAll(data) {
  return postPayload({ action: 'replaceAll', data: normalizeData(data) });
}
