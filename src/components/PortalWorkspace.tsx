import React, { useEffect, useRef, useState } from 'react';
import * as XLSX from 'xlsx';
import {
  CalendarCheck,
  Code2,
  Download,
  FileSpreadsheet,
  Home,
  LogOut,
  Plus,
  Printer,
  RefreshCw,
  Search,
  Upload,
  UserCheck,
  Users,
  X,
} from 'lucide-react';
import {
  buildTeacherShareUrl,
  fetchActivityLogs,
  fetchDailyAttendance,
  fetchDashboard,
  fetchGuruDirectory,
  fetchMonthlyRecap,
  fetchStudents,
  fetchTeacherAttendance,
  fetchUsers,
  importStudentsBatch,
  runSetupAndNormalize,
  saveDailyAttendance,
  saveStudent,
  saveUserAccount,
  toggleStudentStatus,
  unlockUserLogin,
} from '../services/gasApi';
import {
  ActivityLogRow,
  AttendanceStatus,
  DailyAttendanceRow,
  DashboardResponse,
  GuruStafRow,
  MonthlyRecapRow,
  PortalRole,
  StudentRecord,
  TeacherAttendanceLog,
  UserAccountRow,
  UserSession,
} from '../types';
import { SetupWorkbench } from './SetupWorkbench';

interface PortalWorkspaceProps {
  webAppUrl: string;
  initialUser: UserSession;
  onLogout: () => void;
}

type PortalTab = 'dashboard' | 'siswa' | 'absensi' | 'rekap' | 'guruAbsen' | 'pengaturan' | 'panduan';

const EMPTY_STUDENT: StudentRecord = {
  NO_Induk: '',
  NISN: '',
  Nama_Lengkap: '',
  JK: 'L',
  Tempat_Lahir: '',
  Tanggal_Lahir: '',
  Kelas_Saat_Ini: '',
  Status_Siswa: 'Aktif',
  Tahun_Masuk: '',
  Nama_Wali: '',
  Kontak_Wali: '',
  Alamat_Ringkas: '',
  Divisi: '',
  NIK: '',
  NO_KK: '',
};

const EMPTY_USER: UserAccountRow = {
  ID_Pengguna: '',
  Email_Google: '',
  Nama_Lengkap: '',
  Peran: 'Guru',
  Kelas_Diampu: '',
  Mapel_Diampu: '-',
  Status_Aktif: 'Aktif',
};

function todayIsoLocal() {
  const now = new Date();
  const offset = now.getTimezoneOffset() * 60000;
  return new Date(now.getTime() - offset).toISOString().slice(0, 10);
}

function parseCsvObjects(text: string): Record<string, string>[] {
  const firstLine = text.split(/\r?\n/)[0] || '';
  const delim = firstLine.split(';').length > firstLine.split(',').length ? ';' : ',';
  const rows: string[][] = [];
  let cur: string[] = [];
  let val = '';
  let inQuote = false;
  for (let i = 0; i < text.length; i++) {
    const ch = text[i];
    const next = text[i + 1];
    if (ch === '"') {
      if (inQuote && next === '"') {
        val += '"';
        i++;
      } else {
        inQuote = !inQuote;
      }
    } else if (ch === delim && !inQuote) {
      cur.push(val.trim());
      val = '';
    } else if ((ch === '\n' || ch === '\r') && !inQuote) {
      if (ch === '\r' && next === '\n') i++;
      cur.push(val.trim());
      if (cur.some((c) => c !== '')) rows.push(cur);
      cur = [];
      val = '';
    } else {
      val += ch;
    }
  }
  if (val !== '' || cur.length > 0) {
    cur.push(val.trim());
    if (cur.some((c) => c !== '')) rows.push(cur);
  }
  if (rows.length < 2) return [];
  const headers = rows[0];
  return rows.slice(1).map((r) => {
    const obj: Record<string, string> = {};
    headers.forEach((h, idx) => {
      obj[h] = r[idx] || '';
    });
    return obj;
  });
}

export const PortalWorkspace: React.FC<PortalWorkspaceProps> = ({
  webAppUrl,
  initialUser,
  onLogout,
}) => {
  const [user, setUser] = useState<UserSession>(initialUser);
  const [activeTab, setActiveTab] = useState<PortalTab>('dashboard');
  const [toast, setToast] = useState<{ msg: string; type: 'ok' | 'err' } | null>(null);

  // Dashboard
  const [dashboard, setDashboard] = useState<DashboardResponse | null>(null);
  const [loadingDash, setLoadingDash] = useState(false);

  // Students
  const [students, setStudents] = useState<StudentRecord[]>([]);
  const [canEditStudents, setCanEditStudents] = useState(false);
  const [loadingStudents, setLoadingStudents] = useState(false);
  const [filterQuery, setFilterQuery] = useState('');
  const [filterKelas, setFilterKelas] = useState('SEMUA');
  const [filterStatus, setFilterStatus] = useState('Aktif');
  const searchTimerRef = useRef<number | null>(null);

  // Student Modal & Confirm Modal
  const [studentModalOpen, setStudentModalOpen] = useState(false);
  const [editingStudent, setEditingStudent] = useState(false);
  const [studentForm, setStudentForm] = useState<StudentRecord>(EMPTY_STUDENT);
  const [savingStudent, setSavingStudent] = useState(false);
  const [statusConfirm, setStatusConfirm] = useState<{
    noInduk: string;
    nama: string;
    nextStatus: 'Aktif' | 'Berhenti';
  } | null>(null);

  // Import Modal
  const [importModalOpen, setImportModalOpen] = useState(false);
  const [importRows, setImportRows] = useState<Record<string, unknown>[]>([]);
  const [importing, setImporting] = useState(false);

  // Daily Attendance
  const [attDate, setAttDate] = useState(todayIsoLocal);
  const [attKelas, setAttKelas] = useState('');
  const [attRows, setAttRows] = useState<DailyAttendanceRow[]>([]);
  const [attStatusMsg, setAttStatusMsg] = useState('Pilih tanggal dan kelas lalu klik Muat Siswa.');
  const [attCanSave, setAttCanSave] = useState(false);
  const [loadingAtt, setLoadingAtt] = useState(false);
  const [savingAtt, setSavingAtt] = useState(false);

  // Monthly Recap
  const [recapBulan, setRecapBulan] = useState(() => todayIsoLocal().slice(0, 7));
  const [recapKelas, setRecapKelas] = useState('SEMUA');
  const [recapRows, setRecapRows] = useState<MonthlyRecapRow[]>([]);
  const [loadingRecap, setLoadingRecap] = useState(false);

  // Teacher Directory & Attendance
  const [guruSubTab, setGuruSubTab] = useState<'directory' | 'presensi'>('directory');
  const [guruDirectory, setGuruDirectory] = useState<GuruStafRow[]>([]);
  const [guruSearch, setGuruSearch] = useState('');
  const [loadingGuruDir, setLoadingGuruDir] = useState(false);
  const [guruDate, setGuruDate] = useState('');
  const [guruLogs, setGuruLogs] = useState<TeacherAttendanceLog[]>([]);
  const [loadingGuru, setLoadingGuru] = useState(false);

  // Users & Logs (Admin/Kepsek)
  const [usersList, setUsersList] = useState<UserAccountRow[]>([]);
  const [canEditUsers, setCanEditUsers] = useState(false);
  const [activityLogs, setActivityLogs] = useState<ActivityLogRow[]>([]);
  const [userModalOpen, setUserModalOpen] = useState(false);
  const [userForm, setUserForm] = useState<UserAccountRow>(EMPTY_USER);
  const [runningSetup, setRunningSetup] = useState(false);

  function notify(msg: string, type: 'ok' | 'err' = 'ok') {
    setToast({ msg, type });
    window.setTimeout(() => setToast(null), 4000);
  }

  function handleApiError(err: unknown) {
    const msg = err instanceof Error ? err.message : String(err);
    notify(msg, 'err');
    if (msg.indexOf('AUTH_REQUIRED') === 0) {
      window.setTimeout(onLogout, 1200);
    }
  }

  async function loadDashData() {
    setLoadingDash(true);
    try {
      const res = await fetchDashboard(webAppUrl);
      setDashboard(res);
      setUser(res.user);
      if (res.kelasList.length > 0 && !attKelas) {
        setAttKelas(res.kelasList[0]);
      }
    } catch (err) {
      handleApiError(err);
    } finally {
      setLoadingDash(false);
    }
  }

  useEffect(() => {
    void loadDashData();
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, []);

  async function loadStudentsList(q = filterQuery, kls = filterKelas, st = filterStatus) {
    setLoadingStudents(true);
    try {
      const res = await fetchStudents(webAppUrl, { query: q, kelas: kls, status: st });
      setStudents(res.students);
      setCanEditStudents(res.canEdit);
    } catch (err) {
      handleApiError(err);
    } finally {
      setLoadingStudents(false);
    }
  }

  async function loadDailyAtt() {
    if (!attKelas || !attDate) {
      notify('Pilih kelas dan tanggal terlebih dahulu.', 'err');
      return;
    }
    setLoadingAtt(true);
    try {
      const res = await fetchDailyAttendance(webAppUrl, attKelas, attDate);
      setAttRows(res.rows);
      setAttCanSave(res.canSave);
      setAttStatusMsg(
        res.sudahDiabsen
          ? `Absensi kelas ${res.kelas} tanggal ${res.tanggal} sudah tercatat (bisa diperbarui).`
          : `Absensi kelas ${res.kelas} tanggal ${res.tanggal} belum disimpan. Default disetel Hadir.`
      );
    } catch (err) {
      handleApiError(err);
    } finally {
      setLoadingAtt(false);
    }
  }

  async function handleSaveAttendance() {
    setSavingAtt(true);
    try {
      const res = await saveDailyAttendance(webAppUrl, attKelas, attDate, attRows);
      notify(`Absensi tersimpan (${res.inserted} baru, ${res.updated} diperbarui).`, 'ok');
      void loadDashData();
    } catch (err) {
      handleApiError(err);
    } finally {
      setSavingAtt(false);
    }
  }

  async function loadRecap() {
    setLoadingRecap(true);
    try {
      const res = await fetchMonthlyRecap(webAppUrl, recapKelas, recapBulan);
      setRecapRows(res.rows);
    } catch (err) {
      handleApiError(err);
    } finally {
      setLoadingRecap(false);
    }
  }

  async function loadGuruDirectory() {
    setLoadingGuruDir(true);
    try {
      const rows = await fetchGuruDirectory(webAppUrl);
      setGuruDirectory(rows);
    } catch (err) {
      handleApiError(err);
    } finally {
      setLoadingGuruDir(false);
    }
  }

  async function loadGuruAttendance(dateFilter = guruDate) {
    setLoadingGuru(true);
    try {
      const logs = await fetchTeacherAttendance(webAppUrl, dateFilter);
      setGuruLogs(logs);
    } catch (err) {
      handleApiError(err);
    } finally {
      setLoadingGuru(false);
    }
  }

  async function loadUsersAndLogs() {
    try {
      const [uRes, lRes] = await Promise.all([
        fetchUsers(webAppUrl),
        fetchActivityLogs(webAppUrl, 100),
      ]);
      setUsersList(uRes.users);
      setCanEditUsers(uRes.canEdit);
      setActivityLogs(lRes);
    } catch (err) {
      handleApiError(err);
    }
  }

  function handleTabChange(next: PortalTab) {
    setActiveTab(next);
    if (next === 'siswa') void loadStudentsList();
    if (next === 'guruAbsen') {
      void loadGuruDirectory();
      if (isAdminOrKepsek) void loadGuruAttendance();
    }
    if (next === 'pengaturan') void loadUsersAndLogs();
  }

  function exportStudentsExcel() {
    if (students.length === 0) {
      notify('Tampilkan data siswa terlebih dahulu.', 'err');
      return;
    }
    const includeKontak = canEditStudents || students.some((s) => Boolean(s.Kontak_Wali));
    const cleanRows = students.map((s) => {
      const row: Record<string, string> = {
        NO_Induk: s.NO_Induk,
        NISN: s.NISN,
        Nama_Lengkap: s.Nama_Lengkap,
        JK: s.JK,
        Tempat_Lahir: s.Tempat_Lahir,
        Tanggal_Lahir: s.Tanggal_Lahir,
        Kelas_Saat_Ini: s.Kelas_Saat_Ini,
        Status_Siswa: s.Status_Siswa,
        Nama_Wali: s.Nama_Wali,
      };
      if (includeKontak) {
        row.Kontak_Wali = s.Kontak_Wali || '';
      }
      row.Divisi = s.Divisi;
      return row;
    });
    const ws = XLSX.utils.json_to_sheet(cleanRows);
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, 'Data_Siswa');
    XLSX.writeFile(wb, 'Data_Siswa_SMP_NAA.xlsx');
  }

  function exportRecapExcel() {
    if (recapRows.length === 0) {
      notify('Klik Tampilkan Rekap terlebih dahulu.', 'err');
      return;
    }
    const rows = recapRows.map((r, idx) => ({
      No: idx + 1,
      NO_Induk: r.NO_Induk,
      Nama_Siswa: r.Nama_Lengkap,
      Kelas: r.Kelas,
      Hadir: r.H,
      Sakit: r.S,
      Izin: r.I,
      Izin_Pondok: r.IP,
      Alpa: r.A,
      Persentase_Hadir: `${r.Persentase}%`,
    }));
    const ws = XLSX.utils.json_to_sheet(rows);
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, 'Rekap_Absensi');
    XLSX.writeFile(wb, `Rekap_Absensi_${recapBulan}_${recapKelas}.xlsx`);
  }

  function handleImportFileChange(e: React.ChangeEvent<HTMLInputElement>) {
    const file = e.target.files?.[0];
    if (!file) return;
    const ext = file.name.split('.').pop()?.toLowerCase();
    const reader = new FileReader();
    if (ext === 'csv') {
      reader.onload = (ev) => {
        const parsed = parseCsvObjects(String(ev.target?.result || ''));
        setImportRows(
          parsed.filter(
            (r) => (r.NO_Induk || r['NO Induk'] || r.no_induk) && (r.Nama_Lengkap || r['Nama Lengkap'] || r.nama)
          )
        );
      };
      reader.readAsText(file);
    } else {
      reader.onload = (ev) => {
        const wb = XLSX.read(new Uint8Array(ev.target?.result as ArrayBuffer), { type: 'array' });
        const sheet = wb.Sheets[wb.SheetNames[0]];
        const json = XLSX.utils.sheet_to_json<Record<string, unknown>>(sheet, { defval: '' });
        setImportRows(
          json.filter(
            (r) => (r.NO_Induk || r['NO Induk'] || r.no_induk) && (r.Nama_Lengkap || r['Nama Lengkap'] || r.nama)
          )
        );
      };
      reader.readAsArrayBuffer(file);
    }
  }

  function downloadTemplateCsv() {
    const sample =
      'NO_Induk,NISN,Nama_Lengkap,JK,Tempat_Lahir,Tanggal_Lahir,Kelas_Saat_Ini,Status_Siswa,Tahun_Masuk,Nama_Wali,Kontak_Wali,Alamat_Ringkas,Divisi\r\n' +
      '2026001,0123456789,Ahmad Fauzan,L,Banyuwangi,2013-05-14,7A,Aktif,2026,H. Abdurrahman,081234567890,Desa Alasbuluh,Putra';
    const blob = new Blob(['\uFEFF' + sample], { type: 'text/csv;charset=utf-8;' });
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = 'Template_Impor_Siswa_SMP_NAA.csv';
    document.body.appendChild(a);
    a.click();
    document.body.removeChild(a);
    URL.revokeObjectURL(url);
  }

  async function submitImport() {
    setImporting(true);
    try {
      const res = await importStudentsBatch(webAppUrl, importRows);
      setImportModalOpen(false);
      setImportRows([]);
      notify(`Impor selesai: ${res.inserted} baru, ${res.updated} diperbarui, ${res.skipped} dilewati.`, 'ok');
      void loadStudentsList();
      void loadDashData();
    } catch (err) {
      handleApiError(err);
    } finally {
      setImporting(false);
    }
  }

  async function handleSaveStudentForm() {
    setSavingStudent(true);
    try {
      await saveStudent(webAppUrl, studentForm);
      setStudentModalOpen(false);
      notify('Data siswa berhasil disimpan.', 'ok');
      void loadStudentsList();
      void loadDashData();
    } catch (err) {
      handleApiError(err);
    } finally {
      setSavingStudent(false);
    }
  }

  async function confirmStatusChange() {
    if (!statusConfirm) return;
    try {
      await toggleStudentStatus(webAppUrl, statusConfirm.noInduk, statusConfirm.nextStatus);
      setStatusConfirm(null);
      notify('Status siswa berhasil diperbarui.', 'ok');
      void loadStudentsList();
      void loadDashData();
    } catch (err) {
      handleApiError(err);
    }
  }

  async function handleSaveUser() {
    try {
      await saveUserAccount(webAppUrl, userForm);
      setUserModalOpen(false);
      notify('Data pengguna berhasil disimpan.', 'ok');
      void loadUsersAndLogs();
    } catch (err) {
      handleApiError(err);
    }
  }

  async function handleUnlockUser(email: string) {
    try {
      const res = await unlockUserLogin(webAppUrl, email);
      notify(res.message, 'ok');
      void loadUsersAndLogs();
    } catch (err) {
      handleApiError(err);
    }
  }

  async function handleRunSetup() {
    setRunningSetup(true);
    try {
      const res = await runSetupAndNormalize(webAppUrl);
      notify(res.message, 'ok');
      void loadDashData();
      void loadUsersAndLogs();
    } catch (err) {
      handleApiError(err);
    } finally {
      setRunningSetup(false);
    }
  }

  if (activeTab === 'panduan') {
    return (
      <div className="min-h-screen bg-slate-50">
        <SetupWorkbench onBack={() => setActiveTab('dashboard')} backLabel="Kembali ke Portal Sekolah" />
      </div>
    );
  }

  const isAdminOrKepsek = user.peran === 'Admin/TU' || user.peran === 'Kepala Sekolah';
  const isAdmin = user.peran === 'Admin/TU';
  const canManageStudents = user.peran === 'Admin/TU' || user.peran === 'Operator Kesiswaan';
  const kelasOptions = dashboard?.kelasList || [];

  const navTabs: Array<{ id: PortalTab; label: string; icon: React.ReactNode }> = [
    { id: 'dashboard', label: 'Beranda', icon: <Home className="w-4 h-4" /> },
    { id: 'siswa', label: 'Siswa', icon: <Users className="w-4 h-4" /> },
    { id: 'absensi', label: 'Absensi', icon: <CalendarCheck className="w-4 h-4" /> },
    { id: 'rekap', label: 'Rekap', icon: <FileSpreadsheet className="w-4 h-4" /> },
    { id: 'guruAbsen', label: 'Guru', icon: <UserCheck className="w-4 h-4" /> },
  ];
  if (isAdminOrKepsek) {
    navTabs.push({ id: 'pengaturan', label: 'Pengguna', icon: <Users className="w-4 h-4" /> });
  }
  if (isAdmin) {
    navTabs.push({ id: 'panduan', label: 'Code.gs', icon: <Code2 className="w-4 h-4" /> });
  }

  return (
    <div className="min-h-screen bg-slate-50 text-slate-900 pb-20 md:pb-8">
      {/* Toast Notification */}
      {toast && (
        <div
          className={`fixed top-4 right-4 left-4 sm:left-auto sm:max-w-md z-50 px-4 py-3 rounded-xl text-sm font-semibold text-white shadow-lg no-print ${
            toast.type === 'err' ? 'bg-red-600' : 'bg-emerald-700'
          }`}
        >
          {toast.msg}
        </div>
      )}

      {/* Top Header */}
      <header className="sticky top-0 z-30 bg-white border-b border-slate-200 no-print">
        <div className="max-w-6xl mx-auto px-4 h-16 flex items-center justify-between gap-4">
          <div className="flex items-center gap-3 min-w-0">
            <img
              src="./logo-smp-naa.png"
              alt="Logo SMP Nurul Abror Al-Robbaniyin"
              className="w-9 h-9 object-contain shrink-0"
            />
            <div className="min-w-0">
              <div className="text-sm sm:text-base font-bold text-slate-900 truncate">
                SMP Nurul Abror Al-Robbaniyin
              </div>
              <div className="text-xs text-slate-500 truncate">
                {user.nama} · {user.peran}
                {user.peran === 'Guru' && user.kelasDiampu ? ` (Kelas: ${user.kelasDiampu})` : ''}
              </div>
            </div>
          </div>

          <div className="flex items-center gap-2 shrink-0">
            <button
              type="button"
              onClick={onLogout}
              className="inline-flex items-center gap-1.5 px-3 py-2 text-xs font-semibold text-slate-700 bg-white border border-slate-300 rounded-lg hover:bg-slate-50 cursor-pointer"
            >
              <LogOut className="w-3.5 h-3.5" />
              Keluar
            </button>
          </div>
        </div>
      </header>

      <main className="max-w-6xl mx-auto px-4 py-5 space-y-5">
        {/* Desktop Tab Bar */}
        <nav className="hidden md:flex items-center gap-2 border-b border-slate-200 pb-3 no-print flex-wrap">
          {navTabs.map((t) => (
            <button
              key={t.id}
              type="button"
              onClick={() => handleTabChange(t.id)}
              className={`inline-flex items-center gap-2 px-4 py-2 text-sm font-semibold rounded-lg transition-colors cursor-pointer ${
                activeTab === t.id
                  ? 'bg-emerald-50 text-emerald-800 border border-emerald-200'
                  : 'text-slate-600 hover:bg-white hover:text-slate-900'
              }`}
            >
              {t.icon}
              {t.label}
            </button>
          ))}
        </nav>

        {/* TAB 1: BERANDA */}
        {activeTab === 'dashboard' && (
          <div className="space-y-5">
            <div className="grid grid-cols-2 lg:grid-cols-4 gap-3 sm:gap-4">
              <div className="bg-white border border-slate-200 rounded-xl p-4">
                <div className="text-xs text-slate-500">Siswa Aktif</div>
                <div className="text-2xl font-bold text-slate-900 mt-1 tabular-nums">
                  {loadingDash ? '...' : dashboard?.stats.totalSiswaAktif ?? 0}
                </div>
                <div className="text-xs text-slate-500 mt-1 tabular-nums">
                  Putra: {dashboard?.stats.totalPutra ?? 0} · Putri: {dashboard?.stats.totalPutri ?? 0}
                </div>
              </div>
              <div className="bg-white border border-slate-200 rounded-xl p-4">
                <div className="text-xs text-slate-500">Kelas Aktif</div>
                <div className="text-2xl font-bold text-slate-900 mt-1 tabular-nums">
                  {dashboard?.stats.totalKelas ?? 0}
                </div>
                <div className="text-xs text-slate-500 mt-1">
                  {dashboard?.tahunAjaranAktif
                    ? `${dashboard.tahunAjaranAktif.Tahun_Ajaran} · ${dashboard.tahunAjaranAktif.Semester}`
                    : 'TA Aktif'}
                </div>
              </div>
              <div className="bg-white border border-slate-200 rounded-xl p-4">
                <div className="text-xs text-slate-500">Absensi Hari Ini</div>
                <div className="text-2xl font-bold text-slate-900 mt-1 tabular-nums">
                  {dashboard?.stats.absensiHariIniTercatat ?? 0}
                </div>
                <div className="text-xs text-slate-500 mt-1 font-mono">{dashboard?.todayISO || '-'}</div>
              </div>
              <div className="bg-white border border-slate-200 rounded-xl p-4">
                <div className="text-xs text-slate-500">Nonaktif / Lulus</div>
                <div className="text-2xl font-bold text-slate-900 mt-1 tabular-nums">
                  {dashboard?.stats.totalNonAktif ?? 0}
                </div>
                <div className="text-xs text-slate-500 mt-1">Berhenti / Mutasi / Lulus / Lainnya</div>
              </div>
            </div>

            <div className="bg-white border border-slate-200 rounded-xl p-5 space-y-3">
              <h2 className="text-base font-bold text-slate-900">Menu Cepat</h2>
              <div className="flex flex-wrap gap-2.5">
                <button
                  type="button"
                  onClick={() => handleTabChange('absensi')}
                  className="px-4 py-2.5 text-sm font-semibold text-white bg-emerald-700 rounded-lg hover:bg-emerald-800 cursor-pointer"
                >
                  Input Absensi Kelas
                </button>
                <button
                  type="button"
                  onClick={() => handleTabChange('siswa')}
                  className="px-4 py-2.5 text-sm font-semibold text-slate-700 bg-white border border-slate-300 rounded-lg hover:bg-slate-50 cursor-pointer"
                >
                  Daftar Data Siswa
                </button>
                <button
                  type="button"
                  onClick={() => handleTabChange('rekap')}
                  className="px-4 py-2.5 text-sm font-semibold text-slate-700 bg-white border border-slate-300 rounded-lg hover:bg-slate-50 cursor-pointer"
                >
                  Rekap &amp; Ekspor Bulanan
                </button>
              </div>
              <p className="text-xs text-slate-500">
                Kunci penghubung siswa menggunakan <strong>NO Induk</strong>. Siswa non-aktif (Berhenti, Mutasi, Lulus, Meninggal, Tidak Naik, dll.) otomatis tidak masuk daftar absensi kelas.
              </p>
            </div>
          </div>
        )}

        {/* TAB 2: DATA SISWA */}
        {activeTab === 'siswa' && (
          <div className="bg-white border border-slate-200 rounded-xl p-4 sm:p-5 space-y-4">
            <div className="flex flex-wrap items-center justify-between gap-3">
              <h2 className="text-base font-bold text-slate-900">Daftar Siswa</h2>
              <div className="flex flex-wrap gap-2">
                {canManageStudents && (
                  <>
                    <button
                      type="button"
                      onClick={() => {
                        setEditingStudent(false);
                        setStudentForm(EMPTY_STUDENT);
                        setStudentModalOpen(true);
                      }}
                      className="inline-flex items-center gap-1.5 px-3 py-2 text-xs font-semibold text-white bg-emerald-700 rounded-lg hover:bg-emerald-800 cursor-pointer"
                    >
                      <Plus className="w-3.5 h-3.5" />
                      Tambah Siswa
                    </button>
                    <button
                      type="button"
                      onClick={() => {
                        setImportRows([]);
                        setImportModalOpen(true);
                      }}
                      className="inline-flex items-center gap-1.5 px-3 py-2 text-xs font-semibold text-slate-700 bg-white border border-slate-300 rounded-lg hover:bg-slate-50 cursor-pointer"
                    >
                      <Upload className="w-3.5 h-3.5" />
                      Impor Excel/CSV
                    </button>
                  </>
                )}
                <button
                  type="button"
                  onClick={exportStudentsExcel}
                  className="inline-flex items-center gap-1.5 px-3 py-2 text-xs font-semibold text-slate-700 bg-white border border-slate-300 rounded-lg hover:bg-slate-50 cursor-pointer"
                >
                  <Download className="w-3.5 h-3.5" />
                  Ekspor Excel
                </button>
              </div>
            </div>

            <div className="grid sm:grid-cols-3 gap-2.5">
              <div className="relative">
                <Search className="w-4 h-4 text-slate-400 absolute left-3 top-3" />
                <input
                  type="text"
                  value={filterQuery}
                  onChange={(e) => {
                    const val = e.target.value;
                    setFilterQuery(val);
                    if (searchTimerRef.current) window.clearTimeout(searchTimerRef.current);
                    searchTimerRef.current = window.setTimeout(
                      () => void loadStudentsList(val, filterKelas, filterStatus),
                      300
                    );
                  }}
                  placeholder="Cari Nama, NO Induk, NISN, Wali..."
                  className="w-full pl-9 pr-3 py-2 text-sm border border-slate-300 rounded-lg focus:outline-none focus:ring-2 focus:ring-emerald-600"
                />
              </div>
              <select
                value={filterKelas}
                onChange={(e) => {
                  const val = e.target.value;
                  setFilterKelas(val);
                  void loadStudentsList(filterQuery, val, filterStatus);
                }}
                className="w-full px-3 py-2 text-sm border border-slate-300 rounded-lg bg-white"
              >
                <option value="SEMUA">Semua Kelas</option>
                {kelasOptions.map((k) => (
                  <option key={k} value={k}>
                    Kelas {k}
                  </option>
                ))}
              </select>
              <select
                value={filterStatus}
                onChange={(e) => {
                  const val = e.target.value;
                  setFilterStatus(val);
                  void loadStudentsList(filterQuery, filterKelas, val);
                }}
                className="w-full px-3 py-2 text-sm border border-slate-300 rounded-lg bg-white"
              >
                <option value="Aktif">Status: Aktif</option>
                <option value="Non-Aktif">Semua Non-Aktif</option>
                <option value="Berhenti">Status: Berhenti</option>
                <option value="Mutasi">Status: Mutasi</option>
                <option value="Lulus">Status: Lulus</option>
                <option value="Meninggal">Status: Meninggal</option>
                <option value="Tidak Naik">Status: Tidak Naik</option>
                <option value="Tidak Naik Kelas">Status: Tidak Naik Kelas</option>
                <option value="Nonaktif">Status: Nonaktif</option>
                <option value="Semua">Semua Status</option>
              </select>
            </div>

            <div className="text-xs text-slate-500">
              {loadingStudents ? 'Memuat data siswa...' : `Menampilkan ${students.length} siswa`}
            </div>

            {/* Desktop Table */}
            <div className="hidden md:block overflow-x-auto border border-slate-200 rounded-lg">
              <table className="w-full text-left text-sm">
                <thead className="bg-slate-50 border-b border-slate-200 text-xs text-slate-600">
                  <tr>
                    <th className="py-2.5 px-3">NO Induk</th>
                    <th className="py-2.5 px-3">NISN</th>
                    <th className="py-2.5 px-3">Nama Lengkap</th>
                    <th className="py-2.5 px-3">JK</th>
                    <th className="py-2.5 px-3">Kelas</th>
                    <th className="py-2.5 px-3">Status</th>
                    <th className="py-2.5 px-3">Wali &amp; Kontak</th>
                    {canEditStudents && <th className="py-2.5 px-3">Aksi</th>}
                  </tr>
                </thead>
                <tbody className="divide-y divide-slate-200">
                  {students.map((s) => {
                    const nextSt = s.Status_Siswa === 'Aktif' ? 'Berhenti' : 'Aktif';
                    return (
                      <tr key={s.NO_Induk} className="hover:bg-slate-50/80">
                        <td className="py-2.5 px-3 font-mono text-xs">{s.NO_Induk}</td>
                        <td className="py-2.5 px-3 font-mono text-xs">{s.NISN || '-'}</td>
                        <td className="py-2.5 px-3 font-semibold text-slate-900">{s.Nama_Lengkap}</td>
                        <td className="py-2.5 px-3">{s.JK}</td>
                        <td className="py-2.5 px-3">{s.Kelas_Saat_Ini || '-'}</td>
                        <td className="py-2.5 px-3">{s.Status_Siswa}</td>
                        <td className="py-2.5 px-3 text-xs">
                          <div>{s.Nama_Wali || '-'}</div>
                          {s.Kontak_Wali && <div className="text-slate-500">{s.Kontak_Wali}</div>}
                        </td>
                        {canEditStudents && (
                          <td className="py-2.5 px-3 whitespace-nowrap space-x-1.5">
                            <button
                              type="button"
                              onClick={() => {
                                setEditingStudent(true);
                                setStudentForm({ ...EMPTY_STUDENT, ...s });
                                setStudentModalOpen(true);
                              }}
                              className="px-2.5 py-1 text-xs font-semibold border border-slate-300 rounded-md hover:bg-slate-100 cursor-pointer"
                            >
                              Ubah
                            </button>
                            <button
                              type="button"
                              onClick={() =>
                                setStatusConfirm({
                                  noInduk: s.NO_Induk,
                                  nama: s.Nama_Lengkap,
                                  nextStatus: nextSt,
                                })
                              }
                              className={`px-2.5 py-1 text-xs font-semibold rounded-md border cursor-pointer ${
                                s.Status_Siswa === 'Aktif'
                                  ? 'border-red-200 bg-red-50 text-red-700 hover:bg-red-100'
                                  : 'border-emerald-200 bg-emerald-50 text-emerald-800 hover:bg-emerald-100'
                              }`}
                            >
                              {s.Status_Siswa === 'Aktif' ? 'Nonaktifkan' : 'Aktifkan'}
                            </button>
                          </td>
                        )}
                      </tr>
                    );
                  })}
                  {!loadingStudents && students.length === 0 && (
                    <tr>
                      <td colSpan={8} className="py-6 text-center text-slate-500 text-sm">
                        Tidak ada data siswa yang cocok.
                      </td>
                    </tr>
                  )}
                </tbody>
              </table>
            </div>

            {/* Mobile Cards */}
            <div className="md:hidden space-y-2.5">
              {students.map((s) => {
                const nextSt = s.Status_Siswa === 'Aktif' ? 'Berhenti' : 'Aktif';
                return (
                  <div key={s.NO_Induk} className="border border-slate-200 rounded-xl p-3 space-y-1.5">
                    <div className="flex justify-between gap-2">
                      <span className="font-bold text-slate-900 text-sm">{s.Nama_Lengkap}</span>
                      <span className="text-xs text-slate-600 shrink-0">
                        {s.Kelas_Saat_Ini || '-'} · {s.Status_Siswa}
                      </span>
                    </div>
                    <div className="text-xs text-slate-500">
                      NO Induk: {s.NO_Induk} {s.NISN ? `· NISN: ${s.NISN}` : ''} · {s.JK}
                    </div>
                    <div className="text-xs text-slate-500">
                      Wali: {s.Nama_Wali || '-'} {s.Kontak_Wali ? `(${s.Kontak_Wali})` : ''}
                    </div>
                    {canEditStudents && (
                      <div className="pt-1.5 flex gap-2">
                        <button
                          type="button"
                          onClick={() => {
                            setEditingStudent(true);
                            setStudentForm({ ...EMPTY_STUDENT, ...s });
                            setStudentModalOpen(true);
                          }}
                          className="flex-1 py-2 text-xs font-semibold border border-slate-300 rounded-lg cursor-pointer"
                        >
                          Ubah
                        </button>
                        <button
                          type="button"
                          onClick={() =>
                            setStatusConfirm({
                              noInduk: s.NO_Induk,
                              nama: s.Nama_Lengkap,
                              nextStatus: nextSt,
                            })
                          }
                          className={`flex-1 py-2 text-xs font-semibold rounded-lg border cursor-pointer ${
                            s.Status_Siswa === 'Aktif'
                              ? 'border-red-200 bg-red-50 text-red-700'
                              : 'border-emerald-200 bg-emerald-50 text-emerald-800'
                          }`}
                        >
                          {s.Status_Siswa === 'Aktif' ? 'Nonaktifkan' : 'Aktifkan'}
                        </button>
                      </div>
                    )}
                  </div>
                );
              })}
            </div>
          </div>
        )}

        {/* TAB 3: ABSENSI HARIAN */}
        {activeTab === 'absensi' && (
          <div className="bg-white border border-slate-200 rounded-xl p-4 sm:p-5 space-y-4">
            <h2 className="text-base font-bold text-slate-900">Input Absensi Harian per Kelas</h2>
            <div className="grid sm:grid-cols-3 gap-2.5">
              <input
                type="date"
                value={attDate}
                onChange={(e) => setAttDate(e.target.value)}
                className="w-full px-3 py-2.5 text-sm border border-slate-300 rounded-lg"
              />
              <select
                value={attKelas}
                onChange={(e) => setAttKelas(e.target.value)}
                className="w-full px-3 py-2.5 text-sm border border-slate-300 rounded-lg bg-white"
              >
                {kelasOptions.length === 0 && <option value="">Belum ada kelas</option>}
                {kelasOptions.map((k) => (
                  <option key={k} value={k}>
                    Kelas {k}
                  </option>
                ))}
              </select>
              <button
                type="button"
                onClick={loadDailyAtt}
                disabled={loadingAtt}
                className="w-full py-2.5 px-4 text-sm font-semibold text-white bg-emerald-700 rounded-lg hover:bg-emerald-800 disabled:opacity-60 cursor-pointer"
              >
                {loadingAtt ? 'Memuat...' : 'Muat Siswa'}
              </button>
            </div>

            <div className="text-xs text-slate-600">{attStatusMsg}</div>

            {attRows.length > 0 && attCanSave && (
              <div className="flex flex-wrap gap-2">
                <button
                  type="button"
                  onClick={() =>
                    setAttRows((prev) => prev.map((r) => ({ ...r, Status_Kehadiran: 'Hadir' })))
                  }
                  className="px-3 py-2 text-xs font-semibold border border-slate-300 rounded-lg hover:bg-slate-50 cursor-pointer"
                >
                  Tandai Semua Hadir
                </button>
                <button
                  type="button"
                  onClick={handleSaveAttendance}
                  disabled={savingAtt}
                  className="px-4 py-2 text-xs font-semibold text-white bg-emerald-700 rounded-lg hover:bg-emerald-800 disabled:opacity-60 cursor-pointer"
                >
                  {savingAtt ? 'Menyimpan...' : 'Simpan Absensi Kelas'}
                </button>
              </div>
            )}

            <div className="space-y-2.5">
              {attRows.map((row, idx) => {
                const choices: Array<{ val: AttendanceStatus; short: string; activeCls: string }> = [
                  { val: 'Hadir', short: 'Hadir', activeCls: 'bg-emerald-700 text-white border-emerald-700' },
                  { val: 'Sakit', short: 'Sakit', activeCls: 'bg-sky-700 text-white border-sky-700' },
                  { val: 'Izin', short: 'Izin', activeCls: 'bg-amber-600 text-white border-amber-600' },
                  { val: 'Izin Pondok', short: 'Pondok', activeCls: 'bg-violet-700 text-white border-violet-700' },
                  { val: 'Alpa', short: 'Alpa', activeCls: 'bg-red-600 text-white border-red-600' },
                ];
                return (
                  <div key={row.NO_Induk} className="border border-slate-200 rounded-xl p-3 space-y-2">
                    <div className="flex justify-between items-center gap-2">
                      <span className="font-semibold text-sm text-slate-900">
                        {idx + 1}. {row.Nama_Siswa}
                      </span>
                      <span className="text-xs text-slate-500 font-mono">
                        {row.NO_Induk} · {row.JK}
                      </span>
                    </div>
                    <div className="grid grid-cols-5 gap-1.5">
                      {choices.map((ch) => {
                        const selected = row.Status_Kehadiran === ch.val;
                        return (
                          <button
                            key={ch.val}
                            type="button"
                            onClick={() =>
                              setAttRows((prev) =>
                                prev.map((r, i) => (i === idx ? { ...r, Status_Kehadiran: ch.val } : r))
                              )
                            }
                            className={`min-h-[40px] px-1 py-1 text-[11px] sm:text-xs font-semibold rounded-lg border transition-colors cursor-pointer ${
                              selected ? ch.activeCls : 'bg-white text-slate-700 border-slate-300'
                            }`}
                          >
                            {ch.short}
                          </button>
                        );
                      })}
                    </div>
                    <input
                      type="text"
                      value={row.Keterangan}
                      onChange={(e) => {
                        const val = e.target.value;
                        setAttRows((prev) =>
                          prev.map((r, i) => (i === idx ? { ...r, Keterangan: val } : r))
                        );
                      }}
                      placeholder="Catatan opsional (misal: surat dokter / izin pulang)"
                      className="w-full px-3 py-1.5 text-xs border border-slate-200 rounded-lg"
                    />
                  </div>
                );
              })}
            </div>
          </div>
        )}

        {/* TAB 4: REKAP BULANAN & EKSPOR */}
        {activeTab === 'rekap' && (
          <div className="bg-white border border-slate-200 rounded-xl p-4 sm:p-5 space-y-4">
            {/* Kop Surat Khusus Cetak PDF */}
            <div className="hidden print-only border-b-2 border-black pb-3 mb-4">
              <div className="flex items-center justify-center gap-4">
                <img
                  src="./logo-smp-naa.png"
                  alt="Logo SMP Nurul Abror Al-Robbaniyin"
                  className="w-16 h-16 object-contain shrink-0"
                />
                <div className="text-center">
                  <div className="text-xs font-semibold">YAYASAN PONDOK PESANTREN NURUL ABROR AL-ROBBANIYIN</div>
                  <div className="text-lg font-bold">SMP NURUL ABROR AL-ROBBANIYIN</div>
                  <div className="text-[11px]">Alasbuluh, Kec. Wongsorejo, Kab. Banyuwangi</div>
                  <div className="text-xs font-medium mt-0.5">
                    Laporan Rekapitulasi Absensi Siswa Bulanan · Kelas: {recapKelas} · Bulan: {recapBulan}
                  </div>
                </div>
              </div>
            </div>

            <div className="flex flex-wrap items-center justify-between gap-3 no-print">
              <h2 className="text-base font-bold text-slate-900">Rekap Absensi Bulanan</h2>
              <div className="flex flex-wrap gap-2">
                <button
                  type="button"
                  onClick={exportRecapExcel}
                  className="inline-flex items-center gap-1.5 px-3 py-2 text-xs font-semibold text-slate-700 bg-white border border-slate-300 rounded-lg hover:bg-slate-50 cursor-pointer"
                >
                  <Download className="w-3.5 h-3.5" />
                  Ekspor Excel (.xlsx)
                </button>
                <button
                  type="button"
                  onClick={() => {
                    if (recapRows.length === 0) {
                      notify('Tampilkan rekap terlebih dahulu sebelum mencetak PDF.', 'err');
                      return;
                    }
                    window.print();
                  }}
                  className="inline-flex items-center gap-1.5 px-3 py-2 text-xs font-semibold text-white bg-emerald-700 rounded-lg hover:bg-emerald-800 cursor-pointer"
                >
                  <Printer className="w-3.5 h-3.5" />
                  Cetak / Simpan PDF
                </button>
              </div>
            </div>

            <div className="grid sm:grid-cols-3 gap-2.5 no-print">
              <input
                type="month"
                value={recapBulan}
                onChange={(e) => setRecapBulan(e.target.value)}
                className="w-full px-3 py-2 text-sm border border-slate-300 rounded-lg"
              />
              <select
                value={recapKelas}
                onChange={(e) => setRecapKelas(e.target.value)}
                className="w-full px-3 py-2 text-sm border border-slate-300 rounded-lg bg-white"
              >
                <option value="SEMUA">Semua Kelas</option>
                {kelasOptions.map((k) => (
                  <option key={k} value={k}>
                    Kelas {k}
                  </option>
                ))}
              </select>
              <button
                type="button"
                onClick={loadRecap}
                disabled={loadingRecap}
                className="w-full py-2 px-4 text-sm font-semibold text-white bg-emerald-700 rounded-lg hover:bg-emerald-800 cursor-pointer"
              >
                {loadingRecap ? 'Memuat...' : 'Tampilkan Rekap'}
              </button>
            </div>

            <div className="overflow-x-auto border border-slate-200 rounded-lg">
              <table className="w-full text-left text-sm">
                <thead className="bg-slate-50 border-b border-slate-200 text-xs text-slate-600">
                  <tr>
                    <th className="py-2.5 px-3">No</th>
                    <th className="py-2.5 px-3">NO Induk</th>
                    <th className="py-2.5 px-3">Nama Siswa</th>
                    <th className="py-2.5 px-3">Kelas</th>
                    <th className="py-2.5 px-3 text-right">H</th>
                    <th className="py-2.5 px-3 text-right">S</th>
                    <th className="py-2.5 px-3 text-right">I</th>
                    <th className="py-2.5 px-3 text-right">Pondok</th>
                    <th className="py-2.5 px-3 text-right">A</th>
                    <th className="py-2.5 px-3 text-right">% Hadir</th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-slate-200">
                  {recapRows.map((r, i) => (
                    <tr key={r.NO_Induk}>
                      <td className="py-2 px-3 tabular-nums">{i + 1}</td>
                      <td className="py-2 px-3 font-mono text-xs">{r.NO_Induk}</td>
                      <td className="py-2 px-3 font-medium">{r.Nama_Lengkap}</td>
                      <td className="py-2 px-3">{r.Kelas}</td>
                      <td className="py-2 px-3 text-right tabular-nums">{r.H}</td>
                      <td className="py-2 px-3 text-right tabular-nums">{r.S}</td>
                      <td className="py-2 px-3 text-right tabular-nums">{r.I}</td>
                      <td className="py-2 px-3 text-right tabular-nums">{r.IP}</td>
                      <td className="py-2 px-3 text-right tabular-nums">{r.A}</td>
                      <td className="py-2 px-3 text-right font-bold tabular-nums">{r.Persentase}%</td>
                    </tr>
                  ))}
                  {recapRows.length === 0 && (
                    <tr>
                      <td colSpan={10} className="py-6 text-center text-slate-500 text-sm">
                        Pilih bulan dan kelas lalu klik Tampilkan Rekap.
                      </td>
                    </tr>
                  )}
                </tbody>
              </table>
            </div>

            <div className="hidden print-only pt-8">
              <div className="flex justify-end">
                <div className="text-center w-56 text-xs">
                  <div>Mengetahui,</div>
                  <div>Kepala Sekolah</div>
                  <div className="h-14" />
                  <div className="font-bold underline">( ........................................ )</div>
                </div>
              </div>
            </div>
          </div>
        )}

        {/* TAB 5: GURU & STAF + PRESENSI GURU */}
        {activeTab === 'guruAbsen' && (
          <div className="bg-white border border-slate-200 rounded-xl p-4 sm:p-5 space-y-4">
            <div className="flex flex-wrap items-center justify-between gap-3">
              <h2 className="text-base font-bold text-slate-900">
                Data Guru, Staf &amp; Presensi Mengajar
              </h2>
              <div className="inline-flex rounded-lg border border-slate-200 p-0.5 bg-slate-50">
                <button
                  type="button"
                  onClick={() => setGuruSubTab('directory')}
                  className={`px-3 py-1.5 text-xs font-semibold rounded-md cursor-pointer ${
                    guruSubTab === 'directory'
                      ? 'bg-white text-emerald-800 shadow-xs border border-slate-200'
                      : 'text-slate-600 hover:text-slate-900'
                  }`}
                >
                  Daftar Guru &amp; Mapel ({guruDirectory.length})
                </button>
                {isAdminOrKepsek && (
                  <button
                    type="button"
                    onClick={() => {
                      setGuruSubTab('presensi');
                      if (guruLogs.length === 0) void loadGuruAttendance();
                    }}
                    className={`px-3 py-1.5 text-xs font-semibold rounded-md cursor-pointer ${
                      guruSubTab === 'presensi'
                        ? 'bg-white text-emerald-800 shadow-xs border border-slate-200'
                        : 'text-slate-600 hover:text-slate-900'
                    }`}
                  >
                    Log Presensi Guru
                  </button>
                )}
              </div>
            </div>

            {guruSubTab === 'directory' && (
              <div className="space-y-3">
                <div className="flex flex-wrap items-center justify-between gap-2.5">
                  <div className="relative flex-1 min-w-[220px]">
                    <Search className="w-4 h-4 text-slate-400 absolute left-3 top-3" />
                    <input
                      type="text"
                      value={guruSearch}
                      onChange={(e) => setGuruSearch(e.target.value)}
                      placeholder="Cari nama guru, jabatan, mapel, atau kode..."
                      className="w-full pl-9 pr-3 py-2 text-sm border border-slate-300 rounded-lg focus:outline-none focus:ring-2 focus:ring-emerald-600"
                    />
                  </div>
                  <button
                    type="button"
                    onClick={() => void loadGuruDirectory()}
                    disabled={loadingGuruDir}
                    className="inline-flex items-center gap-1.5 px-3 py-2 text-xs font-semibold text-slate-700 bg-white border border-slate-300 rounded-lg hover:bg-slate-50 cursor-pointer"
                  >
                    <RefreshCw className={`w-3.5 h-3.5 ${loadingGuruDir ? 'animate-spin' : ''}`} />
                    Muat Ulang
                  </button>
                </div>

                {(() => {
                  const q = guruSearch.trim().toLowerCase();
                  const filteredGuru = guruDirectory.filter((g) => {
                    if (!q) return true;
                    return (
                      String(g.Nama_Lengkap || '').toLowerCase().includes(q) ||
                      String(g.Jabatan || '').toLowerCase().includes(q) ||
                      String(g.Mapel_Utama || '').toLowerCase().includes(q) ||
                      String(g.Kode_Guru || '').toLowerCase().includes(q)
                    );
                  });

                  return (
                    <>
                      <div className="text-xs text-slate-500">
                        {loadingGuruDir
                          ? 'Memuat daftar guru & staf...'
                          : `Menampilkan ${filteredGuru.length} dari ${guruDirectory.length} guru & staf (sumber: sheet Guru_Staf).`}
                      </div>

                      <div className="hidden md:block overflow-x-auto border border-slate-200 rounded-lg">
                        <table className="w-full text-left text-sm">
                          <thead className="bg-slate-50 border-b border-slate-200 text-xs text-slate-600">
                            <tr>
                              <th className="py-2.5 px-3">Kode</th>
                              <th className="py-2.5 px-3">Nama Guru / Staf</th>
                              <th className="py-2.5 px-3">Jabatan Struktural</th>
                              <th className="py-2.5 px-3">Mapel Diampu</th>
                              <th className="py-2.5 px-3">Status</th>
                            </tr>
                          </thead>
                          <tbody className="divide-y divide-slate-200">
                            {filteredGuru.map((g) => (
                              <tr key={g.ID_Guru || g.Nama_Lengkap} className="hover:bg-slate-50/80">
                                <td className="py-2.5 px-3 font-mono text-xs">{g.Kode_Guru || '-'}</td>
                                <td className="py-2.5 px-3 font-semibold text-slate-900">{g.Nama_Lengkap}</td>
                                <td className="py-2.5 px-3 text-xs text-slate-700">
                                  <div>{g.Jabatan || '-'}</div>
                                  {g.Peran_Presensi && (
                                    <div className="text-[11px] text-slate-500">{g.Peran_Presensi}</div>
                                  )}
                                </td>
                                <td className="py-2.5 px-3 text-xs text-slate-600 max-w-md">{g.Mapel_Utama || '-'}</td>
                                <td className="py-2.5 px-3 text-xs">{g.Status_Aktif || 'Aktif'}</td>
                              </tr>
                            ))}
                            {!loadingGuruDir && filteredGuru.length === 0 && (
                              <tr>
                                <td colSpan={5} className="py-6 text-center text-slate-500 text-sm">
                                  Tidak ada data guru/staf yang cocok.
                                </td>
                              </tr>
                            )}
                          </tbody>
                        </table>
                      </div>

                      <div className="md:hidden space-y-2.5">
                        {filteredGuru.map((g) => (
                          <div key={g.ID_Guru || g.Nama_Lengkap} className="border border-slate-200 rounded-xl p-3 space-y-1">
                            <div className="flex items-start justify-between gap-2">
                              <span className="font-bold text-slate-900 text-sm">{g.Nama_Lengkap}</span>
                              <span className="text-xs font-mono text-slate-500 shrink-0">
                                {g.Kode_Guru ? `Kode ${g.Kode_Guru}` : '-'}
                              </span>
                            </div>
                            <div className="text-xs text-slate-700">
                              {g.Jabatan || '-'} · {g.Status_Aktif || 'Aktif'}
                            </div>
                            {g.Mapel_Utama && g.Mapel_Utama !== '-' && (
                              <div className="text-xs text-slate-500">{g.Mapel_Utama}</div>
                            )}
                          </div>
                        ))}
                      </div>
                    </>
                  );
                })()}
              </div>
            )}

            {guruSubTab === 'presensi' && isAdminOrKepsek && (
              <div className="space-y-4">
                <div className="flex flex-wrap gap-2.5">
                  <input
                    type="date"
                    value={guruDate}
                    onChange={(e) => setGuruDate(e.target.value)}
                    className="px-3 py-2 text-sm border border-slate-300 rounded-lg"
                  />
                  <button
                    type="button"
                    onClick={() => void loadGuruAttendance(guruDate)}
                    disabled={loadingGuru}
                    className="px-4 py-2 text-sm font-semibold text-white bg-emerald-700 rounded-lg hover:bg-emerald-800 cursor-pointer"
                  >
                    Filter Tanggal
                  </button>
                  <button
                    type="button"
                    onClick={() => {
                      setGuruDate('');
                      void loadGuruAttendance('');
                    }}
                    className="px-4 py-2 text-sm font-semibold text-slate-700 bg-white border border-slate-300 rounded-lg hover:bg-slate-50 cursor-pointer"
                  >
                    200 Terbaru
                  </button>
                </div>
                <div className="overflow-x-auto border border-slate-200 rounded-lg">
                  <table className="w-full text-left text-sm">
                    <thead className="bg-slate-50 border-b border-slate-200 text-xs text-slate-600">
                      <tr>
                        <th className="py-2.5 px-3">Tanggal</th>
                        <th className="py-2.5 px-3">Nama</th>
                        <th className="py-2.5 px-3">Jabatan</th>
                        <th className="py-2.5 px-3">Jam Datang</th>
                        <th className="py-2.5 px-3">Status</th>
                        <th className="py-2.5 px-3">Keterangan</th>
                      </tr>
                    </thead>
                    <tbody className="divide-y divide-slate-200">
                      {guruLogs.map((l) => (
                        <tr key={l.id}>
                          <td className="py-2 px-3 font-mono text-xs">{l.tanggal}</td>
                          <td className="py-2 px-3 font-semibold">{l.nama}</td>
                          <td className="py-2 px-3 text-xs">{l.jabatan}</td>
                          <td className="py-2 px-3 font-mono text-xs">{l.jamDatang}</td>
                          <td className="py-2 px-3 text-xs">{l.status}</td>
                          <td className="py-2 px-3 text-xs text-slate-600">{l.keterangan}</td>
                        </tr>
                      ))}
                      {guruLogs.length === 0 && (
                        <tr>
                          <td colSpan={6} className="py-6 text-center text-slate-500 text-sm">
                            Tidak ada catatan presensi guru.
                          </td>
                        </tr>
                      )}
                    </tbody>
                  </table>
                </div>
              </div>
            )}
          </div>
        )}

        {/* TAB 6: PENGGUNA & LOG */}
        {activeTab === 'pengaturan' && isAdminOrKepsek && (
          <div className="space-y-5">
            {isAdmin && (
              <div className="grid md:grid-cols-2 gap-4">
                <div className="bg-white border border-slate-200 rounded-xl p-5 space-y-3">
                  <h2 className="text-base font-bold text-slate-900">Penataan Database &amp; Sinkronisasi Otomatis</h2>
                  <p className="text-xs text-slate-600">
                    Menyalin &amp; merapikan data terbaru dari sheet <strong>DATABASE 03-12-2026</strong> ke sheet <strong>Siswa</strong> tanpa menghapus sheet lama.
                  </p>
                  <button
                    type="button"
                    onClick={handleRunSetup}
                    disabled={runningSetup}
                    className="inline-flex items-center gap-2 px-4 py-2.5 text-sm font-semibold text-white bg-emerald-700 rounded-lg hover:bg-emerald-800 disabled:opacity-60 cursor-pointer"
                  >
                    <RefreshCw className={`w-4 h-4 ${runningSetup ? 'animate-spin' : ''}`} />
                    {runningSetup ? 'Menjalankan Setup...' : 'Jalankan Setup & Rapikan Database Siswa'}
                  </button>
                </div>

                <div className="bg-white border border-slate-200 rounded-xl p-5 space-y-3">
                  <h2 className="text-base font-bold text-slate-900">Akses HP &amp; Kunci URL Server Permanen</h2>
                  <p className="text-xs text-slate-600">
                    Agar HP &amp; semua guru tidak perlu menempel URL <code className="font-mono">/exec</code> lagi, bagikan Link Siap Pakai di bawah atau simpan URL di GitHub Variables (<code className="font-mono">VITE_GAS_WEBAPP_URL</code>) / file <code className="font-mono">public/gas-config.json</code>.
                  </p>
                  <div className="flex flex-wrap gap-2">
                    <button
                      type="button"
                      onClick={() => {
                        const link = buildTeacherShareUrl(webAppUrl);
                        navigator.clipboard
                          .writeText(link)
                          .then(() => notify('Link Portal siap pakai tersalin! Buka link ini di HP.', 'ok'))
                          .catch(() => notify(link, 'ok'));
                      }}
                      className="px-3.5 py-2 text-xs font-semibold text-white bg-emerald-700 rounded-lg hover:bg-emerald-800 cursor-pointer"
                    >
                      Salin Link Siap Pakai untuk HP/Guru
                    </button>
                    <button
                      type="button"
                      onClick={() => {
                        const content = JSON.stringify({ webAppUrl }, null, 2);
                        const blob = new Blob([content], { type: 'application/json;charset=utf-8' });
                        const url = URL.createObjectURL(blob);
                        const a = document.createElement('a');
                        a.href = url;
                        a.download = 'gas-config.json';
                        document.body.appendChild(a);
                        a.click();
                        document.body.removeChild(a);
                        URL.revokeObjectURL(url);
                        notify('File gas-config.json terunduh. Unggah ke folder public/ di GitHub.', 'ok');
                      }}
                      className="px-3.5 py-2 text-xs font-semibold text-slate-700 bg-white border border-slate-300 rounded-lg hover:bg-slate-50 cursor-pointer"
                    >
                      Unduh gas-config.json
                    </button>
                  </div>
                </div>
              </div>
            )}

            <div className="bg-white border border-slate-200 rounded-xl p-5 space-y-3">
              <div className="flex items-center justify-between gap-3">
                <h2 className="text-base font-bold text-slate-900">Daftar Pengguna &amp; Peran</h2>
                {canEditUsers && (
                  <button
                    type="button"
                    onClick={() => {
                      setUserForm(EMPTY_USER);
                      setUserModalOpen(true);
                    }}
                    className="inline-flex items-center gap-1.5 px-3 py-2 text-xs font-semibold text-white bg-emerald-700 rounded-lg hover:bg-emerald-800 cursor-pointer"
                  >
                    <Plus className="w-3.5 h-3.5" />
                    Tambah Pengguna
                  </button>
                )}
              </div>
              <div className="overflow-x-auto border border-slate-200 rounded-lg">
                <table className="w-full text-left text-sm">
                  <thead className="bg-slate-50 border-b border-slate-200 text-xs text-slate-600">
                    <tr>
                      <th className="py-2.5 px-3">Email Google</th>
                      <th className="py-2.5 px-3">Nama</th>
                      <th className="py-2.5 px-3">Peran</th>
                      <th className="py-2.5 px-3">Kelas Diampu</th>
                      <th className="py-2.5 px-3">Status</th>
                      {canEditUsers && <th className="py-2.5 px-3">Aksi</th>}
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-slate-200">
                    {usersList.map((u) => (
                      <tr key={u.Email_Google}>
                        <td className="py-2 px-3 font-mono text-xs">{u.Email_Google}</td>
                        <td className="py-2 px-3 font-medium">{u.Nama_Lengkap}</td>
                        <td className="py-2 px-3 text-xs">{u.Peran}</td>
                        <td className="py-2 px-3 text-xs">{u.Kelas_Diampu}</td>
                        <td className="py-2 px-3 text-xs">{u.Status_Aktif}</td>
                        {canEditUsers && (
                          <td className="py-2 px-3 whitespace-nowrap space-x-1.5">
                            <button
                              type="button"
                              onClick={() => {
                                setUserForm(u);
                                setUserModalOpen(true);
                              }}
                              className="px-2.5 py-1 text-xs font-semibold border border-slate-300 rounded-md hover:bg-slate-100 cursor-pointer"
                            >
                              Ubah
                            </button>
                            <button
                              type="button"
                              onClick={() => void handleUnlockUser(u.Email_Google)}
                              className="px-2.5 py-1 text-xs font-semibold border border-amber-300 bg-amber-50 text-amber-800 rounded-md hover:bg-amber-100 cursor-pointer"
                            >
                              Buka Kunci
                            </button>
                          </td>
                        )}
                      </tr>
                    ))}
                  </tbody>
                </table>
              </div>
            </div>

            <div className="bg-white border border-slate-200 rounded-xl p-5 space-y-3">
              <h2 className="text-base font-bold text-slate-900">Log Aktivitas Terbaru</h2>
              <div className="overflow-x-auto border border-slate-200 rounded-lg">
                <table className="w-full text-left text-xs">
                  <thead className="bg-slate-50 border-b border-slate-200 text-slate-600">
                    <tr>
                      <th className="py-2.5 px-3">Waktu</th>
                      <th className="py-2.5 px-3">Pengguna</th>
                      <th className="py-2.5 px-3">Peran</th>
                      <th className="py-2.5 px-3">Aksi</th>
                      <th className="py-2.5 px-3">Ringkasan</th>
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-slate-200">
                    {activityLogs.map((l) => (
                      <tr key={l.ID_Log}>
                        <td className="py-2 px-3 font-mono whitespace-nowrap">{l.Waktu}</td>
                        <td className="py-2 px-3 font-medium">{l.Nama_Pengguna}</td>
                        <td className="py-2 px-3">{l.Peran}</td>
                        <td className="py-2 px-3 font-mono">{l.Aksi}</td>
                        <td className="py-2 px-3 text-slate-600">{l.Ringkasan_Perubahan}</td>
                      </tr>
                    ))}
                  </tbody>
                </table>
              </div>
            </div>
          </div>
        )}
      </main>

      {/* Mobile Fixed Bottom Nav */}
      <nav className="md:hidden fixed bottom-0 left-0 right-0 bg-white border-t border-slate-200 z-40 flex justify-around px-1 py-1.5 no-print">
        {navTabs.slice(0, 5).map((t) => (
          <button
            key={t.id}
            type="button"
            onClick={() => handleTabChange(t.id)}
            className={`flex flex-col items-center justify-center flex-1 py-1.5 rounded-lg text-[11px] font-semibold cursor-pointer ${
              activeTab === t.id ? 'text-emerald-700 bg-emerald-50' : 'text-slate-500'
            }`}
          >
            {t.icon}
            <span className="mt-0.5 truncate max-w-[64px]">{t.label}</span>
          </button>
        ))}
      </nav>

      {/* MODAL SISWA */}
      {studentModalOpen && (
        <div className="fixed inset-0 bg-slate-900/50 z-50 flex items-center justify-center p-4">
          <div className="bg-white rounded-xl max-w-2xl w-full max-h-[90vh] overflow-y-auto p-5 space-y-4">
            <div className="flex items-center justify-between">
              <h3 className="text-base font-bold">{editingStudent ? 'Ubah Data Siswa' : 'Tambah Siswa Baru'}</h3>
              <button type="button" onClick={() => setStudentModalOpen(false)} className="p-1.5 rounded-lg hover:bg-slate-100">
                <X className="w-4 h-4" />
              </button>
            </div>
            <div className="grid sm:grid-cols-2 gap-3 text-sm">
              <div>
                <label className="block text-xs font-semibold text-slate-600 mb-1">NO Induk (Wajib, Unik)</label>
                <input
                  value={studentForm.NO_Induk}
                  readOnly={editingStudent}
                  onChange={(e) => setStudentForm({ ...studentForm, NO_Induk: e.target.value })}
                  className="w-full px-3 py-2 border border-slate-300 rounded-lg read-only:bg-slate-100"
                />
              </div>
              <div>
                <label className="block text-xs font-semibold text-slate-600 mb-1">NISN</label>
                <input
                  value={studentForm.NISN}
                  onChange={(e) => setStudentForm({ ...studentForm, NISN: e.target.value })}
                  className="w-full px-3 py-2 border border-slate-300 rounded-lg"
                />
              </div>
              <div>
                <label className="block text-xs font-semibold text-slate-600 mb-1">Nama Lengkap (Wajib)</label>
                <input
                  value={studentForm.Nama_Lengkap}
                  onChange={(e) => setStudentForm({ ...studentForm, Nama_Lengkap: e.target.value })}
                  className="w-full px-3 py-2 border border-slate-300 rounded-lg"
                />
              </div>
              <div>
                <label className="block text-xs font-semibold text-slate-600 mb-1">Jenis Kelamin</label>
                <select
                  value={studentForm.JK}
                  onChange={(e) => setStudentForm({ ...studentForm, JK: e.target.value })}
                  className="w-full px-3 py-2 border border-slate-300 rounded-lg bg-white"
                >
                  <option value="L">Laki-laki (L)</option>
                  <option value="P">Perempuan (P)</option>
                </select>
              </div>
              <div>
                <label className="block text-xs font-semibold text-slate-600 mb-1">Tempat Lahir</label>
                <input
                  value={studentForm.Tempat_Lahir}
                  onChange={(e) => setStudentForm({ ...studentForm, Tempat_Lahir: e.target.value })}
                  className="w-full px-3 py-2 border border-slate-300 rounded-lg"
                />
              </div>
              <div>
                <label className="block text-xs font-semibold text-slate-600 mb-1">Tanggal Lahir</label>
                <input
                  type="date"
                  value={studentForm.Tanggal_Lahir}
                  onChange={(e) => setStudentForm({ ...studentForm, Tanggal_Lahir: e.target.value })}
                  className="w-full px-3 py-2 border border-slate-300 rounded-lg"
                />
              </div>
              <div>
                <label className="block text-xs font-semibold text-slate-600 mb-1">Kelas Saat Ini</label>
                <input
                  value={studentForm.Kelas_Saat_Ini}
                  placeholder="Misal: 7A, 8UNGGULAN"
                  onChange={(e) => setStudentForm({ ...studentForm, Kelas_Saat_Ini: e.target.value })}
                  className="w-full px-3 py-2 border border-slate-300 rounded-lg"
                />
              </div>
              <div>
                <label className="block text-xs font-semibold text-slate-600 mb-1">Status Siswa</label>
                <select
                  value={studentForm.Status_Siswa}
                  onChange={(e) => setStudentForm({ ...studentForm, Status_Siswa: e.target.value })}
                  className="w-full px-3 py-2 border border-slate-300 rounded-lg bg-white"
                >
                  <option value="Aktif">Aktif</option>
                  <option value="Berhenti">Berhenti</option>
                  <option value="Mutasi">Mutasi</option>
                  <option value="Lulus">Lulus</option>
                  <option value="Meninggal">Meninggal</option>
                  <option value="Tidak Naik">Tidak Naik</option>
                  <option value="Tidak Naik Kelas">Tidak Naik Kelas</option>
                  <option value="Nonaktif">Nonaktif</option>
                  {![
                    'Aktif',
                    'Berhenti',
                    'Mutasi',
                    'Lulus',
                    'Meninggal',
                    'Tidak Naik',
                    'Tidak Naik Kelas',
                    'Nonaktif',
                  ].includes(studentForm.Status_Siswa) && (
                    <option value={studentForm.Status_Siswa}>{studentForm.Status_Siswa}</option>
                  )}
                </select>
              </div>
              <div>
                <label className="block text-xs font-semibold text-slate-600 mb-1">Nama Wali</label>
                <input
                  value={studentForm.Nama_Wali}
                  onChange={(e) => setStudentForm({ ...studentForm, Nama_Wali: e.target.value })}
                  className="w-full px-3 py-2 border border-slate-300 rounded-lg"
                />
              </div>
              <div>
                <label className="block text-xs font-semibold text-slate-600 mb-1">Kontak Wali (No HP/WA)</label>
                <input
                  value={studentForm.Kontak_Wali}
                  onChange={(e) => setStudentForm({ ...studentForm, Kontak_Wali: e.target.value })}
                  className="w-full px-3 py-2 border border-slate-300 rounded-lg"
                />
              </div>
              <div>
                <label className="block text-xs font-semibold text-slate-600 mb-1">NIK Siswa</label>
                <input
                  value={studentForm.NIK || ''}
                  onChange={(e) => setStudentForm({ ...studentForm, NIK: e.target.value })}
                  className="w-full px-3 py-2 border border-slate-300 rounded-lg"
                />
              </div>
              <div>
                <label className="block text-xs font-semibold text-slate-600 mb-1">NO KK</label>
                <input
                  value={studentForm.NO_KK || ''}
                  onChange={(e) => setStudentForm({ ...studentForm, NO_KK: e.target.value })}
                  className="w-full px-3 py-2 border border-slate-300 rounded-lg"
                />
              </div>
            </div>
            <div className="flex justify-end gap-2 pt-2">
              <button
                type="button"
                onClick={() => setStudentModalOpen(false)}
                className="px-4 py-2 text-xs font-semibold border border-slate-300 rounded-lg"
              >
                Batal
              </button>
              <button
                type="button"
                disabled={savingStudent}
                onClick={handleSaveStudentForm}
                className="px-4 py-2 text-xs font-semibold text-white bg-emerald-700 rounded-lg hover:bg-emerald-800 disabled:opacity-60 cursor-pointer"
              >
                {savingStudent ? 'Menyimpan...' : 'Simpan Data Siswa'}
              </button>
            </div>
          </div>
        </div>
      )}

      {/* MODAL KONFIRMASI STATUS SISWA */}
      {statusConfirm && (
        <div className="fixed inset-0 bg-slate-900/50 z-50 flex items-center justify-center p-4">
          <div className="bg-white rounded-xl max-w-md w-full p-5 space-y-4">
            <h3 className="text-base font-bold">Konfirmasi Status Siswa</h3>
            <p className="text-sm text-slate-600">
              Ubah status <strong>{statusConfirm.nama}</strong> (NO Induk: {statusConfirm.noInduk}) menjadi{' '}
              <strong>{statusConfirm.nextStatus}</strong>?
            </p>
            <div className="flex justify-end gap-2">
              <button
                type="button"
                onClick={() => setStatusConfirm(null)}
                className="px-4 py-2 text-xs font-semibold border border-slate-300 rounded-lg"
              >
                Batal
              </button>
              <button
                type="button"
                onClick={confirmStatusChange}
                className="px-4 py-2 text-xs font-semibold text-white bg-emerald-700 rounded-lg hover:bg-emerald-800 cursor-pointer"
              >
                Ya, Ubah Status
              </button>
            </div>
          </div>
        </div>
      )}

      {/* MODAL IMPOR EXCEL / CSV */}
      {importModalOpen && (
        <div className="fixed inset-0 bg-slate-900/50 z-50 flex items-center justify-center p-4">
          <div className="bg-white rounded-xl max-w-2xl w-full max-h-[90vh] overflow-y-auto p-5 space-y-4">
            <div className="flex items-center justify-between">
              <h3 className="text-base font-bold">Impor Siswa dari Excel / CSV</h3>
              <button type="button" onClick={() => setImportModalOpen(false)} className="p-1.5 rounded-lg hover:bg-slate-100">
                <X className="w-4 h-4" />
              </button>
            </div>
            <p className="text-xs text-slate-600">
              Mendukung file <strong>.xlsx, .xls, dan .csv</strong>. Kolom wajib: <strong>NO_Induk</strong> (atau NO Induk) dan <strong>Nama_Lengkap</strong> (atau Nama Lengkap).
            </p>
            <div className="flex flex-wrap items-center gap-2">
              <input
                type="file"
                accept=".csv,.xlsx,.xls"
                onChange={handleImportFileChange}
                className="flex-1 text-xs border border-slate-300 rounded-lg p-2"
              />
              <button
                type="button"
                onClick={downloadTemplateCsv}
                className="px-3 py-2 text-xs font-semibold border border-slate-300 rounded-lg hover:bg-slate-50 cursor-pointer"
              >
                Unduh Template CSV
              </button>
            </div>
            <div className="text-xs text-slate-600">
              {importRows.length > 0
                ? `Terbaca ${importRows.length} baris siswa valid siap diimpor.`
                : 'Belum ada file dipilih.'}
            </div>
            <div className="flex justify-end gap-2">
              <button
                type="button"
                onClick={() => setImportModalOpen(false)}
                className="px-4 py-2 text-xs font-semibold border border-slate-300 rounded-lg"
              >
                Batal
              </button>
              <button
                type="button"
                disabled={importRows.length === 0 || importing}
                onClick={submitImport}
                className="px-4 py-2 text-xs font-semibold text-white bg-emerald-700 rounded-lg hover:bg-emerald-800 disabled:opacity-60 cursor-pointer"
              >
                {importing ? 'Mengimpor...' : 'Mulai Impor ke Sheet Siswa'}
              </button>
            </div>
          </div>
        </div>
      )}

      {/* MODAL PENGGUNA */}
      {userModalOpen && (
        <div className="fixed inset-0 bg-slate-900/50 z-50 flex items-center justify-center p-4">
          <div className="bg-white rounded-xl max-w-lg w-full p-5 space-y-4">
            <div className="flex items-center justify-between">
              <h3 className="text-base font-bold">Kelola Pengguna</h3>
              <button type="button" onClick={() => setUserModalOpen(false)} className="p-1.5 rounded-lg hover:bg-slate-100">
                <X className="w-4 h-4" />
              </button>
            </div>
            <div className="grid sm:grid-cols-2 gap-3 text-sm">
              <div>
                <label className="block text-xs font-semibold text-slate-600 mb-1">Email Google (Wajib)</label>
                <input
                  type="email"
                  value={userForm.Email_Google}
                  onChange={(e) => setUserForm({ ...userForm, Email_Google: e.target.value })}
                  className="w-full px-3 py-2 border border-slate-300 rounded-lg"
                />
              </div>
              <div>
                <label className="block text-xs font-semibold text-slate-600 mb-1">Nama Lengkap</label>
                <input
                  value={userForm.Nama_Lengkap}
                  onChange={(e) => setUserForm({ ...userForm, Nama_Lengkap: e.target.value })}
                  className="w-full px-3 py-2 border border-slate-300 rounded-lg"
                />
              </div>
              <div>
                <label className="block text-xs font-semibold text-slate-600 mb-1">Peran</label>
                <select
                  value={userForm.Peran}
                  onChange={(e) => {
                    const nextRole = e.target.value as PortalRole;
                    setUserForm({
                      ...userForm,
                      Peran: nextRole,
                      Kelas_Diampu:
                        nextRole === 'Guru' && userForm.Kelas_Diampu.trim().toUpperCase() === 'SEMUA'
                          ? ''
                          : userForm.Kelas_Diampu,
                    });
                  }}
                  className="w-full px-3 py-2 border border-slate-300 rounded-lg bg-white"
                >
                  <option value="Guru">Guru</option>
                  <option value="Operator Kesiswaan">Operator Kesiswaan</option>
                  <option value="Kepala Sekolah">Kepala Sekolah</option>
                  <option value="Admin/TU">Admin/TU</option>
                </select>
              </div>
              <div>
                <label className="block text-xs font-semibold text-slate-600 mb-1">Kelas Diampu</label>
                <input
                  value={userForm.Kelas_Diampu}
                  placeholder={userForm.Peran === 'Guru' ? 'Misal: 7A,7B (kosong = tanpa akses)' : 'Misal: SEMUA atau 7A,7B'}
                  onChange={(e) => setUserForm({ ...userForm, Kelas_Diampu: e.target.value })}
                  className="w-full px-3 py-2 border border-slate-300 rounded-lg"
                />
                {userForm.Peran === 'Guru' && (
                  <p className="text-[11px] text-slate-500 mt-1">
                    Kosong = belum punya akses kelas. Isi kelas dipisah koma, misal: 7A, 7B.
                  </p>
                )}
              </div>
              <div>
                <label className="block text-xs font-semibold text-slate-600 mb-1">Mapel Diampu</label>
                <input
                  value={userForm.Mapel_Diampu}
                  onChange={(e) => setUserForm({ ...userForm, Mapel_Diampu: e.target.value })}
                  className="w-full px-3 py-2 border border-slate-300 rounded-lg"
                />
              </div>
              <div>
                <label className="block text-xs font-semibold text-slate-600 mb-1">Status</label>
                <select
                  value={userForm.Status_Aktif}
                  onChange={(e) => setUserForm({ ...userForm, Status_Aktif: e.target.value })}
                  className="w-full px-3 py-2 border border-slate-300 rounded-lg bg-white"
                >
                  <option value="Aktif">Aktif</option>
                  <option value="Nonaktif">Nonaktif</option>
                </select>
              </div>
            </div>
            <div className="flex justify-end gap-2 pt-2">
              <button
                type="button"
                onClick={() => setUserModalOpen(false)}
                className="px-4 py-2 text-xs font-semibold border border-slate-300 rounded-lg"
              >
                Batal
              </button>
              <button
                type="button"
                onClick={handleSaveUser}
                className="px-4 py-2 text-xs font-semibold text-white bg-emerald-700 rounded-lg hover:bg-emerald-800 cursor-pointer"
              >
                Simpan Pengguna
              </button>
            </div>
          </div>
        </div>
      )}
    </div>
  );
};
