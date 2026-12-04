import React, { useMemo, useState } from 'react';
import {
  ArrowLeft,
  Check,
  CheckSquare,
  Code2,
  Copy,
  Database,
  Download,
  FileSpreadsheet,
  ListChecks,
  Search,
  ShieldCheck,
  Square,
  Upload,
} from 'lucide-react';
import codeGsRaw from '../gas/Code.gs?raw';

interface SetupWorkbenchProps {
  onBack?: () => void;
  backLabel?: string;
}

type GuideTab = 'panduan' | 'codegs' | 'database' | 'cleaner';

const SHEET_SPECS = [
  {
    name: 'Pengguna',
    keyColumn: 'Email_Google',
    purpose: 'Daftar email Google yang diizinkan masuk beserta peran dan kelas diampu.',
    columns: [
      'ID_Pengguna',
      'Email_Google',
      'Nama_Lengkap',
      'Peran',
      'Kelas_Diampu',
      'Mapel_Diampu',
      'Status_Aktif',
      'Terakhir_Login',
    ],
    note: 'Peran: Admin/TU, Kepala Sekolah, Guru, Operator Kesiswaan.',
  },
  {
    name: 'Siswa',
    keyColumn: 'NO_Induk',
    purpose: 'Data induk siswa bersih hasil penataan otomatis dari DATABASE 03-12-2026.',
    columns: [
      'NO_Induk',
      'NISN',
      'Nama_Lengkap',
      'JK',
      'Tempat_Lahir',
      'Tanggal_Lahir',
      'Kelas_Saat_Ini',
      'Status_Siswa',
      'Tahun_Masuk',
      'Nama_Wali',
      'Kontak_Wali',
      'Alamat_Ringkas',
      'Divisi',
      'NIK',
      'NO_KK',
      'Nama_Ayah',
      'Nama_Ibu',
      'Asal_Sekolah',
      'Tanggal_Mutasi',
      'Sekolah_Tujuan',
      'Tahun_Lulus',
      'URL_Foto',
      'Diperbarui_Pada',
    ],
    note: 'NIK & NO_KK otomatis disensor server saat diakses oleh peran Guru.',
  },
  {
    name: 'Guru_Staf',
    keyColumn: 'ID_Guru',
    purpose: 'Direktori guru & staf hasil sinkronisasi otomatis dari Master_Guru_Staf.',
    columns: [
      'ID_Guru',
      'Kode_Guru',
      'Nama_Lengkap',
      'Jabatan',
      'Peran_Presensi',
      'Mapel_Utama',
      'No_HP',
      'Email_Google',
      'Status_Aktif',
    ],
    note: 'Terisi otomatis oleh setupTahap1().',
  },
  {
    name: 'Kelas',
    keyColumn: 'Nama_Kelas',
    purpose: 'Daftar rombel aktif (7A–7D, 7UNGGULAN, 8A–8E, 8UNGGULAN, 9A–9H).',
    columns: [
      'ID_Kelas',
      'Nama_Kelas',
      'Tingkat',
      'Kategori_Rombel',
      'Wali_Kelas',
      'Kapasitas',
      'Tahun_Ajaran',
      'Status_Aktif',
    ],
    note: 'Otomatis mendeteksi kelas baru dari data siswa aktif.',
  },
  {
    name: 'Tahun_Ajaran',
    keyColumn: 'ID_TA',
    purpose: 'Penanda tahun ajaran dan semester aktif sekolah.',
    columns: ['ID_TA', 'Tahun_Ajaran', 'Semester', 'Tanggal_Mulai', 'Tanggal_Selesai', 'Status'],
    note: 'Default: 2026/2027 Semester Ganjil (Aktif).',
  },
  {
    name: 'Absensi_Siswa',
    keyColumn: 'ID_Absensi',
    purpose: 'Catatan absensi harian siswa per kelas dan bulan.',
    columns: [
      'ID_Absensi',
      'Tanggal',
      'Bulan',
      'Tahun_Ajaran',
      'Semester',
      'Kelas',
      'NO_Induk',
      'Nama_Siswa',
      'Status_Kehadiran',
      'Keterangan',
      'Dicatat_Oleh',
      'Diperbarui_Pada',
    ],
    note: 'Status: Hadir, Sakit, Izin, Izin Pondok, Alpa.',
  },
  {
    name: 'Absensi_Guru / Presensi_Guru_dengan_Mapel_SMP_NAA 02',
    keyColumn: 'ID',
    purpose: 'Sheet presensi guru yang sudah berjalan tetap dibaca apa adanya.',
    columns: [
      'ID',
      'Timestamp',
      'Tanggal',
      'Hari',
      'Nama',
      'Jabatan',
      'Mapel Diampu Hari Ini',
      'Jam Datang',
      'Status',
      'Keterangan',
    ],
    note: 'Ditampilkan khusus untuk Admin/TU dan Kepala Sekolah.',
  },
  {
    name: 'Log_Aktivitas',
    keyColumn: 'ID_Log',
    purpose: 'Jejak audit siapa mengubah apa dan kapan.',
    columns: [
      'ID_Log',
      'Waktu',
      'Email_Pengguna',
      'Nama_Pengguna',
      'Peran',
      'Aksi',
      'Target_Sheet',
      'ID_Data',
      'Ringkasan_Perubahan',
    ],
    note: 'Otomatis mencatat login, ubah siswa, impor, simpan absensi, dan setup.',
  },
];

const CHECKLIST_ITEMS = [
  {
    id: 'gh-1',
    title: '1. Pastikan Anda membuka file Spreadsheet SALINAN',
    detail: 'Jangan dulu mencoba di file asli. Buka salinan Spreadsheet yang sudah berisi DATABASE 03-12-2026 & Presensi Guru.',
  },
  {
    id: 'gh-2',
    title: '2. Tempel Code.gs ke Ekstensi > Apps Script',
    detail: 'Salin seluruh kode dari tab "Kode Code.gs" di bawah lalu ganti isi Code.gs di Apps Script dan tekan Simpan (Ctrl+S). Tidak perlu membuat file HTML di Apps Script.',
  },
  {
    id: 'gh-3',
    title: '3. Isi Script Properties (PIN_ADMIN & PIN_PORTAL)',
    detail: 'Di Apps Script buka ikon Gerigi (Project Settings) > Script Properties > tambah PIN_ADMIN (khusus Admin/TU) dan PIN_PORTAL (untuk Guru/Kepsek/Kesiswaan).',
  },
  {
    id: 'gh-4',
    title: '4. Jalankan fungsi setupTahap1() satu kali',
    detail: 'Pilih "setupTahap1" di toolbar atas editor Apps Script > klik Run > izinkan akses Google. Cek apakah sheet Siswa & Pengguna sudah muncul rapi.',
  },
  {
    id: 'gh-5',
    title: '5. Deploy Web App dengan akses "Siapa saja (Anyone)"',
    detail: 'Klik Deploy > Manage Deployments > Edit > Versi Baru (agar link Presensi Guru lama tidak berubah). Setel Execute as: Me dan Who has access: Anyone, lalu salin URL berakhiran /exec.',
  },
  {
    id: 'gh-6',
    title: '6. Unggah proyek web React ini ke GitHub & aktifkan GitHub Pages',
    detail: 'Buat repositori baru di GitHub > unggah seluruh isi proyek ini > buka Settings > Pages > pilih Source: GitHub Actions. Alamat web statis otomatis aktif dalam 1–2 menit.',
  },
  {
    id: 'gh-7',
    title: '7. Hubungkan URL Apps Script & Uji Login',
    detail: 'Buka web GitHub Pages di HP/Laptop > tempel URL Apps Script (/exec) di bagian Pengaturan Server > klik Uji Koneksi > masuk pakai Email Google Anda & PIN_ADMIN.',
  },
];

function downloadTextFile(content: string, filename: string, mime = 'text/plain;charset=utf-8') {
  const blob = new Blob([content], { type: mime });
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = filename;
  document.body.appendChild(a);
  a.click();
  document.body.removeChild(a);
  URL.revokeObjectURL(url);
}

function parseCsvRows(text: string): string[][] {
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
  return rows;
}

function normalizeDateLocal(raw: string): string {
  const s = (raw || '').trim();
  if (!s || s === '-' || s === '0') return '';
  const m1 = s.match(/^(\d{4})[/-](\d{1,2})[/-](\d{1,2})/);
  if (m1) return `${m1[1]}-${m1[2].padStart(2, '0')}-${m1[3].padStart(2, '0')}`;
  const m2 = s.match(/^(\d{1,2})[/-](\d{1,2})[/-](\d{4})/);
  if (m2) return `${m2[3]}-${m2[2].padStart(2, '0')}-${m2[1].padStart(2, '0')}`;
  return s;
}

export const SetupWorkbench: React.FC<SetupWorkbenchProps> = ({ onBack, backLabel = 'Kembali ke Login' }) => {
  const [tab, setTab] = useState<GuideTab>('panduan');
  const [copied, setCopied] = useState(false);
  const [codeSearch, setCodeSearch] = useState('');
  const [checkedIds, setCheckedIds] = useState<Record<string, boolean>>(() => {
    try {
      const raw = localStorage.getItem('smp_naa_github_checklist');
      return raw ? JSON.parse(raw) : {};
    } catch {
      return {};
    }
  });
  const [cleanedPreview, setCleanedPreview] = useState<{
    fileName: string;
    validCount: number;
    skippedCount: number;
    csvOutput: string;
    sampleRows: Array<{ noInduk: string; nama: string; kelas: string; status: string; tglLahir: string }>;
  } | null>(null);

  const codeLinesCount = useMemo(() => codeGsRaw.split('\n').length, []);
  const filteredCode = useMemo(() => {
    const lines = codeGsRaw.split('\n');
    if (!codeSearch.trim()) return lines.join('\n');
    const q = codeSearch.toLowerCase();
    return lines.filter((l) => l.toLowerCase().includes(q)).join('\n');
  }, [codeSearch]);

  const doneCount = CHECKLIST_ITEMS.filter((item) => checkedIds[item.id]).length;

  function toggleChecklist(id: string) {
    setCheckedIds((prev) => {
      const next = { ...prev, [id]: !prev[id] };
      try {
        localStorage.setItem('smp_naa_github_checklist', JSON.stringify(next));
      } catch {
        // ignore
      }
      return next;
    });
  }

  async function copyCodeGs() {
    try {
      await navigator.clipboard.writeText(codeGsRaw);
      setCopied(true);
      setTimeout(() => setCopied(false), 2400);
    } catch {
      downloadTextFile(codeGsRaw, 'Code.gs');
    }
  }

  function handleCsvCleanUpload(event: React.ChangeEvent<HTMLInputElement>) {
    const file = event.target.files?.[0];
    if (!file) return;
    const reader = new FileReader();
    reader.onload = (e) => {
      const matrix = parseCsvRows(String(e.target?.result || ''));
      if (matrix.length < 2) return;
      const headerIdx = matrix.findIndex((row) => {
        const joined = row.join('|').toLowerCase();
        return joined.includes('nama lengkap') || joined.includes('no induk');
      });
      const hIdx = headerIdx >= 0 ? headerIdx : 0;
      const headers = matrix[hIdx].map((h) => h.trim().toLowerCase().replace(/\s+/g, ' '));
      const findCol = (names: string[]) => headers.findIndex((h) => names.includes(h));

      const iNoInduk = findCol(['no induk', 'no_induk', 'nis']);
      const iNisn = findCol(['nisn']);
      const iNama = findCol(['nama lengkap', 'nama_lengkap', 'nama']);
      const iJk = findCol(['jk', 'jenis kelamin']);
      const iTempat = findCol(['tempat lahir', 'tempat_lahir']);
      const iTgl = findCol(['tanggal lahir', 'tanggal_lahir']);
      const iKelas = findCol(['kelas saat ini', 'kelas_saat_ini']);
      const iAyah = findCol(['nama ayah', 'nama_ayah', 'nama wali']);
      const iIbu = findCol(['nama ibu', 'nama_ibu']);
      const iHp = findCol(['no hp', 'no_hp', 'kontak wali']);
      const iDivisi = findCol(['divisi']);
      const iNik = findCol(['nik']);
      const iKk = findCol(['no kk', 'no_kk']);
      const iLulus = findCol(['tahun lulus', 'tahun_lulus']);

      const outHeaders = [
        'NO_Induk', 'NISN', 'Nama_Lengkap', 'JK', 'Tempat_Lahir', 'Tanggal_Lahir',
        'Kelas_Saat_Ini', 'Status_Siswa', 'Nama_Wali', 'Kontak_Wali', 'Divisi', 'NIK', 'NO_KK',
      ];
      const outLines = [outHeaders.join(',')];
      const samples: Array<{ noInduk: string; nama: string; kelas: string; status: string; tglLahir: string }> = [];
      let validCount = 0;
      let skippedCount = 0;

      for (let r = hIdx + 1; r < matrix.length; r++) {
        const row = matrix[r];
        const noInduk = iNoInduk >= 0 ? (row[iNoInduk] || '').trim() : '';
        const nama = iNama >= 0 ? (row[iNama] || '').trim() : '';
        if (!noInduk || !nama || /^(nama|jumlah|putra|putri|kelas)$/i.test(nama)) {
          skippedCount++;
          continue;
        }
        const rawKelas = iKelas >= 0 ? (row[iKelas] || '').trim().toUpperCase() : '';
        const rawLulus = iLulus >= 0 ? (row[iLulus] || '').trim() : '';
        const isValidClass = /^[789][\s\-]*[A-Z][A-Z0-9\s\-]*$/.test(rawKelas);
        let status = 'Aktif';
        let cleanKelas = isValidClass ? rawKelas.replace(/^([789])[\s\-]+/, '$1').replace(/\s+/g, '') : '';
        if (!isValidClass) {
          if (/^(BERHENTI|KELUAR|DO)$/i.test(rawKelas)) {
            status = 'Berhenti';
          } else if (/^(MUTASI|PINDAH)$/i.test(rawKelas)) {
            status = 'Mutasi';
          } else if (/^(LULUS|ALUMNI)$/i.test(rawKelas) || rawLulus) {
            status = 'Lulus';
          } else if (rawKelas && rawKelas !== '-' && rawKelas !== '0') {
            status = rawKelas
              .toLowerCase()
              .replace(/\s+/g, ' ')
              .replace(/\b\w/g, (c) => c.toUpperCase());
          } else {
            status = 'Nonaktif';
          }
        } else if (rawLulus) {
          status = 'Lulus';
          cleanKelas = '';
        }
        const rawJk = iJk >= 0 ? (row[iJk] || '').trim().toUpperCase() : '';
        const jk = rawJk.startsWith('P') ? 'P' : rawJk.startsWith('L') ? 'L' : rawJk;
        const tglLahir = normalizeDateLocal(iTgl >= 0 ? row[iTgl] || '' : '');
        const wali = (iAyah >= 0 ? row[iAyah] : '') || (iIbu >= 0 ? row[iIbu] : '') || '-';

        const values = [
          noInduk, iNisn >= 0 ? row[iNisn] || '' : '', nama, jk, iTempat >= 0 ? row[iTempat] || '' : '',
          tglLahir, cleanKelas, status, wali, iHp >= 0 ? row[iHp] || '' : '', iDivisi >= 0 ? row[iDivisi] || '' : '',
          iNik >= 0 ? row[iNik] || '' : '', iKk >= 0 ? row[iKk] || '' : '',
        ];
        outLines.push(values.map((v) => `"${String(v).replace(/"/g, '""')}"`).join(','));
        validCount++;
        if (samples.length < 8) {
          samples.push({ noInduk, nama, kelas: cleanKelas || '-', status, tglLahir: tglLahir || '-' });
        }
      }

      setCleanedPreview({
        fileName: file.name,
        validCount,
        skippedCount,
        csvOutput: '\uFEFF' + outLines.join('\r\n'),
        sampleRows: samples,
      });
    };
    reader.readAsText(file);
  }

  return (
    <div className="max-w-6xl mx-auto px-4 py-6 space-y-6">
      <div className="flex flex-wrap items-center justify-between gap-4 border-b border-slate-200 pb-4">
        <div>
          <h1 className="text-xl sm:text-2xl font-bold text-slate-900">
            Panduan Pemasangan GitHub Pages &amp; Backend Code.gs
          </h1>
          <p className="text-sm text-slate-600 mt-0.5">
            Arsitektur Web Statis GitHub + API Token Aman di Google Apps Script untuk SMP Nurul Abror Al-Robbaniyin.
          </p>
        </div>
        {onBack && (
          <button
            type="button"
            onClick={onBack}
            className="inline-flex items-center gap-2 px-4 py-2 text-xs font-semibold text-slate-700 bg-white border border-slate-300 rounded-lg hover:bg-slate-50 cursor-pointer"
          >
            <ArrowLeft className="w-4 h-4" />
            {backLabel}
          </button>
        )}
      </div>

      <div className="flex flex-wrap gap-2">
        {[
          { id: 'panduan' as GuideTab, label: 'Langkah & Checklist', icon: <ListChecks className="w-4 h-4" /> },
          { id: 'codegs' as GuideTab, label: 'Kode Backend Code.gs', icon: <Code2 className="w-4 h-4" /> },
          { id: 'database' as GuideTab, label: 'Struktur 8 Sheet', icon: <Database className="w-4 h-4" /> },
          { id: 'cleaner' as GuideTab, label: 'Rapikan CSV Siswa', icon: <FileSpreadsheet className="w-4 h-4" /> },
        ].map((item) => (
          <button
            key={item.id}
            type="button"
            onClick={() => setTab(item.id)}
            className={`inline-flex items-center gap-2 px-4 py-2.5 text-xs sm:text-sm font-semibold rounded-lg border transition-colors cursor-pointer ${
              tab === item.id
                ? 'bg-emerald-700 text-white border-emerald-700'
                : 'bg-white text-slate-700 border-slate-200 hover:bg-slate-50'
            }`}
          >
            {item.icon}
            {item.label}
          </button>
        ))}
      </div>

      {tab === 'panduan' && (
        <div className="space-y-6">
          <div className="bg-emerald-50 border border-emerald-200 rounded-xl p-4 flex items-start gap-3">
            <ShieldCheck className="w-5 h-5 text-emerald-700 shrink-0 mt-0.5" />
            <div className="text-sm text-emerald-950 space-y-1">
              <div className="font-bold">Cara Kerja Keamanan API (GitHub + Apps Script)</div>
              <p className="text-emerald-900">
                Data siswa (<strong>NIK, NO KK, No HP Wali</strong>) tidak pernah dibuka lewat URL <code className="font-mono text-xs">doGet</code>. Semua permintaan data siswa &amp; absensi hanya diproses lewat <code className="font-mono text-xs">doPost</code> yang wajib membawa <strong>Token Sesi Login</strong> (Email Google + PIN), disaring per peran, dilindungi <code className="font-mono text-xs">LockService</code>, dan dicatat ke <code className="font-mono text-xs">Log_Aktivitas</code>.
              </p>
            </div>
          </div>

          <div className="bg-white border border-slate-200 rounded-xl overflow-hidden">
            <div className="px-5 py-4 border-b border-slate-200 flex items-center justify-between">
              <h2 className="font-bold text-slate-900">Daftar Cek Pemasangan dari Nol</h2>
              <span className="text-xs font-semibold text-emerald-800 tabular-nums">
                {doneCount} / {CHECKLIST_ITEMS.length} selesai
              </span>
            </div>
            <div className="divide-y divide-slate-200">
              {CHECKLIST_ITEMS.map((item) => {
                const checked = Boolean(checkedIds[item.id]);
                return (
                  <button
                    key={item.id}
                    type="button"
                    onClick={() => toggleChecklist(item.id)}
                    className="w-full text-left p-4 flex items-start gap-3 hover:bg-slate-50 cursor-pointer"
                  >
                    {checked ? (
                      <CheckSquare className="w-5 h-5 text-emerald-700 shrink-0 mt-0.5" />
                    ) : (
                      <Square className="w-5 h-5 text-slate-400 shrink-0 mt-0.5" />
                    )}
                    <div>
                      <div className={`text-sm font-semibold ${checked ? 'line-through text-slate-400' : 'text-slate-900'}`}>
                        {item.title}
                      </div>
                      <div className="text-xs text-slate-600 mt-0.5">{item.detail}</div>
                    </div>
                  </button>
                );
              })}
            </div>
          </div>

          <div className="grid md:grid-cols-2 gap-4">
            <div className="bg-white border border-slate-200 rounded-xl p-5 space-y-2 text-sm">
              <h3 className="font-bold text-slate-900">Tips Agar Guru Tinggal Klik Link (Tanpa Ketik URL Server)</h3>
              <p className="text-slate-600">
                Setelah situs GitHub Pages Anda aktif, Anda bisa membagikan link dengan tambahan <code className="font-mono text-xs">?api=URL_APPS_SCRIPT_ANDA</code> sekali saja di grup WhatsApp guru. Browser HP guru akan otomatis menyimpan alamat server tersebut sehingga selanjutnya cukup memasukkan <strong>Email &amp; PIN</strong>.
              </p>
              <p className="text-slate-600">
                Alternatif permanen: di GitHub masuk ke <strong>Settings &gt; Secrets and variables &gt; Actions &gt; Variables</strong> lalu tambahkan <code className="font-mono text-xs">VITE_GAS_WEBAPP_URL</code> berisi link <code className="font-mono text-xs">/exec</code> Anda.
              </p>
            </div>

            <div className="bg-white border border-slate-200 rounded-xl p-5 space-y-2 text-sm">
              <h3 className="font-bold text-slate-900">Batas Kuota &amp; Saran Arsip Tahun Ajaran</h3>
              <p className="text-slate-600">
                Akun Gmail gratis dibatasi maksimal 6 menit per eksekusi dan 90 menit total per hari. Simpan absensi 1 kelas hanya membutuhkan ~1–2 detik.
              </p>
              <p className="text-slate-600">
                <strong>Saran Arsip:</strong> Setiap akhir tahun ajaran, gandakan Spreadsheet (<code className="font-mono text-xs">File &gt; Make a copy</code>) sebagai arsip (misal <em>Arsip 2026/2027</em>), lalu bersihkan baris lama di tab <code className="font-mono text-xs">Absensi_Siswa</code> agar sistem tetap ringan untuk 635+ siswa.
              </p>
            </div>
          </div>
        </div>
      )}

      {tab === 'codegs' && (
        <div className="space-y-4">
          <div className="flex flex-wrap items-center justify-between gap-3">
            <div>
              <h2 className="text-lg font-bold text-slate-900">Kode Backend Lengkap (Code.gs)</h2>
              <p className="text-xs text-slate-600">
                {codeLinesCount} baris · Mendukung API bertoken (<code className="font-mono">portal_*</code>) untuk web GitHub sekaligus tetap kompatibel penuh dengan Presensi Guru lama.
              </p>
            </div>
            <div className="flex items-center gap-2">
              <button
                type="button"
                onClick={copyCodeGs}
                className="inline-flex items-center gap-2 px-4 py-2 text-xs font-semibold text-white bg-emerald-700 rounded-lg hover:bg-emerald-800 cursor-pointer"
              >
                {copied ? <Check className="w-4 h-4" /> : <Copy className="w-4 h-4" />}
                {copied ? 'Code.gs Tersalin' : 'Salin Semua Code.gs'}
              </button>
              <button
                type="button"
                onClick={() => downloadTextFile(codeGsRaw, 'Code.gs')}
                className="inline-flex items-center gap-2 px-4 py-2 text-xs font-semibold text-slate-700 bg-white border border-slate-300 rounded-lg hover:bg-slate-50 cursor-pointer"
              >
                <Download className="w-4 h-4" />
                Unduh File Code.gs
              </button>
            </div>
          </div>

          <div className="relative">
            <Search className="w-4 h-4 text-slate-400 absolute left-3 top-3" />
            <input
              type="text"
              value={codeSearch}
              onChange={(e) => setCodeSearch(e.target.value)}
              placeholder="Cari nama fungsi di Code.gs (misal: setupTahap1, handlePortalPost_, LockService)..."
              className="w-full pl-9 pr-4 py-2 text-sm bg-white border border-slate-200 rounded-lg focus:outline-none focus:ring-2 focus:ring-emerald-600"
            />
          </div>

          <div className="bg-slate-900 text-slate-100 rounded-xl border border-slate-800 overflow-hidden">
            <pre className="p-4 text-xs font-mono overflow-x-auto max-h-[540px] leading-relaxed">
              {filteredCode}
            </pre>
          </div>
        </div>
      )}

      {tab === 'database' && (
        <div className="bg-white border border-slate-200 rounded-xl overflow-hidden">
          <div className="px-5 py-4 border-b border-slate-200">
            <h2 className="font-bold text-slate-900">Struktur 8 Sheet Database Tahap 1</h2>
            <p className="text-xs text-slate-600 mt-0.5">
              Seluruh sheet ini dibuat otomatis oleh fungsi <code className="font-mono">setupTahap1()</code> tanpa menghapus <code className="font-mono">DATABASE 03-12-2026</code> maupun tab Presensi Guru lama.
            </p>
          </div>
          <div className="overflow-x-auto">
            <table className="w-full text-left text-sm">
              <thead className="bg-slate-50 border-b border-slate-200 text-xs text-slate-600">
                <tr>
                  <th className="py-3 px-4 font-semibold">Nama Sheet</th>
                  <th className="py-3 px-4 font-semibold">Kunci</th>
                  <th className="py-3 px-4 font-semibold">Daftar Kolom</th>
                  <th className="py-3 px-4 font-semibold">Catatan</th>
                </tr>
              </thead>
              <tbody className="divide-y divide-slate-200">
                {SHEET_SPECS.map((s) => (
                  <tr key={s.name} className="align-top">
                    <td className="py-3 px-4 font-semibold text-slate-900 whitespace-nowrap">
                      {s.name}
                      <div className="text-xs font-normal text-slate-500 mt-0.5 whitespace-normal max-w-[210px]">
                        {s.purpose}
                      </div>
                    </td>
                    <td className="py-3 px-4 font-mono text-xs text-emerald-800 whitespace-nowrap">{s.keyColumn}</td>
                    <td className="py-3 px-4 font-mono text-xs text-slate-700 leading-relaxed">{s.columns.join(' | ')}</td>
                    <td className="py-3 px-4 text-xs text-slate-600 min-w-[180px]">{s.note}</td>
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
        </div>
      )}

      {tab === 'cleaner' && (
        <div className="bg-white border border-slate-200 rounded-xl p-6 space-y-4">
          <div>
            <h2 className="font-bold text-slate-900">Alat Bantu Rapikan CSV DATABASE 03-12-2026</h2>
            <p className="text-xs text-slate-600 mt-1">
              Berjalan 100% lokal di browser Anda untuk mengubah file CSV lama menjadi format siap impor ke sheet <code className="font-mono">Siswa</code>.
            </p>
          </div>
          <label className="flex flex-col items-center justify-center border border-dashed border-slate-300 rounded-xl p-8 bg-slate-50 hover:bg-slate-100 cursor-pointer">
            <Upload className="w-7 h-7 text-emerald-700 mb-2" />
            <span className="text-sm font-semibold text-slate-900">Pilih File CSV Ekspor dari DATABASE 03-12-2026</span>
            <span className="text-xs text-slate-500 mt-1">Memisahkan status BERHENTI, menyeragamkan tanggal, &amp; membuang tabel rekap samping</span>
            <input type="file" accept=".csv" onChange={handleCsvCleanUpload} className="hidden" />
          </label>

          {cleanedPreview && (
            <div className="space-y-4 pt-2">
              <div className="flex flex-wrap items-center justify-between gap-4 border-b border-slate-200 pb-3">
                <div className="text-sm text-slate-700">
                  <strong>{cleanedPreview.fileName}</strong> · <span className="tabular-nums">{cleanedPreview.validCount} siswa valid</span> · <span className="tabular-nums">{cleanedPreview.skippedCount} baris dilewati</span>
                </div>
                <button
                  type="button"
                  onClick={() => downloadTextFile(cleanedPreview.csvOutput, 'Siswa_Rapi_Siap_Impor.csv', 'text/csv;charset=utf-8')}
                  className="inline-flex items-center gap-2 px-4 py-2 text-xs font-semibold text-white bg-emerald-700 rounded-lg hover:bg-emerald-800 cursor-pointer"
                >
                  <Download className="w-4 h-4" />
                  Unduh Siswa_Rapi_Siap_Impor.csv
                </button>
              </div>
              <div className="overflow-x-auto border border-slate-200 rounded-lg">
                <table className="w-full text-left text-xs">
                  <thead className="bg-slate-50 border-b border-slate-200">
                    <tr>
                      <th className="py-2 px-3">NO Induk</th>
                      <th className="py-2 px-3">Nama Lengkap</th>
                      <th className="py-2 px-3">Kelas</th>
                      <th className="py-2 px-3">Status</th>
                      <th className="py-2 px-3">Tgl Lahir</th>
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-slate-200">
                    {cleanedPreview.sampleRows.map((row) => (
                      <tr key={row.noInduk}>
                        <td className="py-2 px-3 font-mono">{row.noInduk}</td>
                        <td className="py-2 px-3 font-medium">{row.nama}</td>
                        <td className="py-2 px-3">{row.kelas}</td>
                        <td className="py-2 px-3">{row.status}</td>
                        <td className="py-2 px-3 font-mono">{row.tglLahir}</td>
                      </tr>
                    ))}
                  </tbody>
                </table>
              </div>
            </div>
          )}
        </div>
      )}
    </div>
  );
};
