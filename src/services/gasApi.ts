import {
  ActivityLogRow,
  DailyAttendanceRow,
  DashboardResponse,
  GuruStafRow,
  MonthlyRecapRow,
  StudentRecord,
  TeacherAttendanceLog,
  UserAccountRow,
  UserSession,
} from '../types';

const LS_API_URL_KEY = 'smp_naa_gas_webapp_url';
const LS_TOKEN_KEY = 'smp_naa_portal_session_token';

export function getInitialWebAppUrl(): string {
  try {
    const params = new URLSearchParams(window.location.search);
    const fromQuery = params.get('api')?.trim();
    if (fromQuery && fromQuery.startsWith('https://script.google.com/')) {
      localStorage.setItem(LS_API_URL_KEY, fromQuery);
      return fromQuery;
    }
    const fromStorage = localStorage.getItem(LS_API_URL_KEY)?.trim();
    if (fromStorage) return fromStorage;
  } catch {
    // ignore storage errors
  }
  const fromEnv = (import.meta.env.VITE_GAS_WEBAPP_URL as string | undefined)?.trim();
  return fromEnv || '';
}

export function saveWebAppUrl(url: string): string {
  const clean = url.trim();
  try {
    if (clean) {
      localStorage.setItem(LS_API_URL_KEY, clean);
    } else {
      localStorage.removeItem(LS_API_URL_KEY);
    }
  } catch {
    // ignore
  }
  return clean;
}

export function buildTeacherShareUrl(webAppUrl: string): string {
  const base = `${window.location.origin}${window.location.pathname}`;
  return `${base}?api=${encodeURIComponent(webAppUrl.trim())}`;
}

export async function loadPublicGasConfigUrl(): Promise<string> {
  try {
    const controller = new AbortController();
    const timer = window.setTimeout(() => controller.abort(), 2500);
    const res = await fetch('./gas-config.json', {
      cache: 'no-store',
      signal: controller.signal,
    });
    window.clearTimeout(timer);
    if (!res.ok) return '';
    const json = (await res.json()) as { webAppUrl?: string };
    const candidate = String(json?.webAppUrl || '').trim();
    if (/^https:\/\/script\.google\.com\/macros\/s\/.+\/exec/i.test(candidate)) {
      saveWebAppUrl(candidate);
      return candidate;
    }
    return '';
  } catch {
    return '';
  }
}

export function getStoredSessionToken(): string {
  try {
    return localStorage.getItem(LS_TOKEN_KEY) || '';
  } catch {
    return '';
  }
}

export function saveStoredSessionToken(token: string) {
  try {
    if (token) {
      localStorage.setItem(LS_TOKEN_KEY, token);
    } else {
      localStorage.removeItem(LS_TOKEN_KEY);
    }
  } catch {
    // ignore
  }
}

async function callGasPost<T = unknown>(
  webAppUrl: string,
  action: string,
  payload: Record<string, unknown> = {}
): Promise<T> {
  const url = webAppUrl.trim();
  if (!url) {
    throw new Error('Alamat Server Apps Script (/exec) belum diisi.');
  }
  if (!/^https:\/\/script\.google\.com\/macros\/s\/.+\/exec/i.test(url)) {
    throw new Error('Format URL Apps Script tidak valid. Harus diawali https://script.google.com/macros/s/... dan diakhiri /exec');
  }

  let response: Response;
  try {
    // Menggunakan text/plain agar browser tidak memicu CORS preflight OPTIONS yang ditolak Apps Script
    response = await fetch(url, {
      method: 'POST',
      headers: {
        'Content-Type': 'text/plain;charset=utf-8',
      },
      body: JSON.stringify({
        action,
        sessionToken: getStoredSessionToken(),
        ...payload,
      }),
    });
  } catch {
    throw new Error(
      'Gagal menghubungi Google Apps Script. Pastikan internet aktif, URL berakhiran /exec benar, dan akses Web App disetel ke "Siapa saja (Anyone)".'
    );
  }

  const rawText = await response.text();
  let parsed: Record<string, unknown>;
  try {
    parsed = JSON.parse(rawText);
  } catch {
    throw new Error(
      'Respon dari Apps Script bukan JSON yang valid. Pastikan Web App di-deploy ulang (Versi Baru) dan akses disetel "Siapa saja (Anyone)".'
    );
  }

  if (parsed.status === 'error') {
    const msg = String(parsed.message || 'Terjadi kesalahan di server Apps Script.');
    if (msg.indexOf('AUTH_REQUIRED') === 0) {
      saveStoredSessionToken('');
    }
    throw new Error(msg);
  }

  return parsed as T;
}

export async function pingGasServer(webAppUrl: string) {
  return callGasPost<{
    status: string;
    message: string;
    spreadsheetName: string;
    hasLegacySiswa: boolean;
    siswaRowCount: number;
  }>(webAppUrl, 'portal_ping');
}

export async function loginWithEmailPin(webAppUrl: string, email: string, pin: string) {
  const res = await callGasPost<{
    status: string;
    sessionToken: string;
    user: UserSession;
  }>(webAppUrl, 'portal_login', { email, pin });
  saveStoredSessionToken(res.sessionToken);
  return res;
}

export async function checkActiveSession(webAppUrl: string) {
  const res = await callGasPost<{
    status: string;
    authenticated: boolean;
    user: UserSession;
  }>(webAppUrl, 'portal_check_session');
  return res.user;
}

export async function logoutSession(webAppUrl: string) {
  try {
    await callGasPost(webAppUrl, 'portal_logout');
  } finally {
    saveStoredSessionToken('');
  }
}

export async function fetchDashboard(webAppUrl: string): Promise<DashboardResponse> {
  const res = await callGasPost<{ data: DashboardResponse }>(webAppUrl, 'portal_dashboard');
  return res.data;
}

export async function fetchStudents(
  webAppUrl: string,
  filters: { query: string; kelas: string; status: string }
): Promise<{ students: StudentRecord[]; total: number; canEdit: boolean }> {
  const res = await callGasPost<{
    data: { students: StudentRecord[]; total: number; canEdit: boolean };
  }>(webAppUrl, 'portal_get_students', { filters });
  return res.data;
}

export async function saveStudent(webAppUrl: string, data: StudentRecord) {
  const res = await callGasPost<{ data: { mode: string; id: string } }>(
    webAppUrl,
    'portal_save_student',
    { data }
  );
  return res.data;
}

export async function toggleStudentStatus(
  webAppUrl: string,
  noInduk: string,
  newStatus: 'Aktif' | 'Berhenti' | 'Mutasi' | 'Lulus'
) {
  const res = await callGasPost<{ data: { mode: string; id: string } }>(
    webAppUrl,
    'portal_toggle_student_status',
    { noInduk, newStatus }
  );
  return res.data;
}

export async function importStudentsBatch(webAppUrl: string, rows: Record<string, unknown>[]) {
  const res = await callGasPost<{
    data: { inserted: number; updated: number; skipped: number };
  }>(webAppUrl, 'portal_import_students', { rows });
  return res.data;
}

export async function fetchDailyAttendance(
  webAppUrl: string,
  kelas: string,
  tanggal: string
): Promise<{
  kelas: string;
  tanggal: string;
  sudahDiabsen: boolean;
  canSave: boolean;
  rows: DailyAttendanceRow[];
}> {
  const res = await callGasPost<{
    data: {
      kelas: string;
      tanggal: string;
      sudahDiabsen: boolean;
      canSave: boolean;
      rows: DailyAttendanceRow[];
    };
  }>(webAppUrl, 'portal_get_daily_attendance', { kelas, tanggal });
  return res.data;
}

export async function saveDailyAttendance(
  webAppUrl: string,
  kelas: string,
  tanggal: string,
  entries: DailyAttendanceRow[]
): Promise<{ inserted: number; updated: number }> {
  const res = await callGasPost<{ data: { inserted: number; updated: number } }>(
    webAppUrl,
    'portal_save_daily_attendance',
    { kelas, tanggal, entries }
  );
  return res.data;
}

export async function fetchMonthlyRecap(
  webAppUrl: string,
  kelas: string,
  bulan: string
): Promise<{ kelas: string; bulan: string; rows: MonthlyRecapRow[] }> {
  const res = await callGasPost<{
    data: { kelas: string; bulan: string; rows: MonthlyRecapRow[] };
  }>(webAppUrl, 'portal_get_monthly_recap', { kelas, bulan });
  return res.data;
}

export async function fetchTeacherAttendance(
  webAppUrl: string,
  tanggal: string
): Promise<TeacherAttendanceLog[]> {
  const res = await callGasPost<{ data: { logs: TeacherAttendanceLog[] } }>(
    webAppUrl,
    'portal_get_teacher_attendance',
    { tanggal }
  );
  return res.data.logs;
}

export async function fetchGuruDirectory(webAppUrl: string): Promise<GuruStafRow[]> {
  const res = await callGasPost<{ data: { rows: GuruStafRow[] } }>(
    webAppUrl,
    'portal_get_guru_directory'
  );
  return res.data.rows;
}

export async function fetchUsers(
  webAppUrl: string
): Promise<{ users: UserAccountRow[]; canEdit: boolean }> {
  const res = await callGasPost<{ data: { users: UserAccountRow[]; canEdit: boolean } }>(
    webAppUrl,
    'portal_get_users'
  );
  return res.data;
}

export async function saveUserAccount(webAppUrl: string, data: UserAccountRow) {
  const res = await callGasPost<{ data: { mode: string; id: string } }>(
    webAppUrl,
    'portal_save_user',
    { data }
  );
  return res.data;
}

export async function unlockUserLogin(webAppUrl: string, email: string) {
  const res = await callGasPost<{ data: { status: string; email: string; message: string } }>(
    webAppUrl,
    'portal_unlock_user',
    { email }
  );
  return res.data;
}

export async function fetchActivityLogs(
  webAppUrl: string,
  limit = 100
): Promise<ActivityLogRow[]> {
  const res = await callGasPost<{ data: { logs: ActivityLogRow[] } }>(
    webAppUrl,
    'portal_get_activity_logs',
    { limit }
  );
  return res.data.logs;
}

export async function runSetupAndNormalize(webAppUrl: string): Promise<{ message: string }> {
  const res = await callGasPost<{ data: { message: string } }>(
    webAppUrl,
    'portal_run_setup'
  );
  return res.data;
}
