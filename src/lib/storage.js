import { emptyData, normalizeData } from './utils.js';

const DATA_KEY = 'business_dashboard_data_v1';
const LOGIN_KEY = 'business_dashboard_logged_in_v1';

export function loadLocalData() {
  try {
    const raw = localStorage.getItem(DATA_KEY);
    return raw ? normalizeData(JSON.parse(raw)) : normalizeData(emptyData);
  } catch (error) {
    console.warn('Failed to load local data', error);
    return normalizeData(emptyData);
  }
}

export function saveLocalData(data) {
  localStorage.setItem(DATA_KEY, JSON.stringify(normalizeData(data)));
}

export function isLoggedIn() {
  return sessionStorage.getItem(LOGIN_KEY) === 'true';
}

export function setLoggedIn(value) {
  if (value) sessionStorage.setItem(LOGIN_KEY, 'true');
  else sessionStorage.removeItem(LOGIN_KEY);
}
