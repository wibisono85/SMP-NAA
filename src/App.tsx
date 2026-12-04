import React, { useEffect, useState } from 'react';
import { BookOpen, CheckCircle2, KeyRound, Link2, Loader2, ShieldCheck } from 'lucide-react';
import { PortalWorkspace } from './components/PortalWorkspace';
import { SetupWorkbench } from './components/SetupWorkbench';
import {
  buildTeacherShareUrl,
  checkActiveSession,
  getInitialWebAppUrl,
  getStoredSessionToken,
  loadPublicGasConfigUrl,
  loginWithEmailPin,
  logoutSession,
  pingGasServer,
  saveStoredSessionToken,
  saveWebAppUrl,
} from './services/gasApi';
import { UserSession } from './types';

export default function App() {
  const [webAppUrl, setWebAppUrl] = useState<string>(getInitialWebAppUrl);
  const [urlDraft, setUrlDraft] = useState<string>(getInitialWebAppUrl);
  const [showUrlSetup, setShowUrlSetup] = useState<boolean>(() => !getInitialWebAppUrl());

  const [checkingSession, setCheckingSession] = useState<boolean>(() =>
    Boolean(!getInitialWebAppUrl() || getStoredSessionToken())
  );
  const [activeUser, setActiveUser] = useState<UserSession | null>(null);
  const [showGuide, setShowGuide] = useState<boolean>(false);

  const [email, setEmail] = useState('');
  const [pin, setPin] = useState('');
  const [loggingIn, setLoggingIn] = useState(false);
  const [testingUrl, setTestingUrl] = useState(false);

  const [errorMsg, setErrorMsg] = useState('');
  const [infoMsg, setInfoMsg] = useState('');
  const [copiedShareLink, setCopiedShareLink] = useState(false);

  useEffect(() => {
    let cancelled = false;

    async function bootstrap() {
      let url = getInitialWebAppUrl();
      if (!url) {
        url = await loadPublicGasConfigUrl();
        if (!cancelled && url) {
          setWebAppUrl(url);
          setUrlDraft(url);
          setShowUrlSetup(false);
        }
      }

      const token = getStoredSessionToken();
      if (!token || !url) {
        if (!cancelled) setCheckingSession(false);
        return;
      }

      try {
        const user = await checkActiveSession(url);
        if (!cancelled) setActiveUser(user);
      } catch {
        saveStoredSessionToken('');
      } finally {
        if (!cancelled) setCheckingSession(false);
      }
    }

    void bootstrap();
    return () => {
      cancelled = true;
    };
  }, []);

  async function handleTestAndSaveUrl() {
    setErrorMsg('');
    setInfoMsg('');
    const clean = urlDraft.trim();
    if (!clean) {
      setErrorMsg('Tempel URL Web App Apps Script (berakhiran /exec) terlebih dahulu.');
      return;
    }

    setTestingUrl(true);
    try {
      const res = await pingGasServer(clean);
      saveWebAppUrl(clean);
      setWebAppUrl(clean);
      setShowUrlSetup(false);
      setInfoMsg(
        `Terhubung ke "${res.spreadsheetName}" (${res.siswaRowCount} siswa di sheet Siswa). Silakan masuk dengan Email & PIN.`
      );
    } catch (err) {
      setErrorMsg(err instanceof Error ? err.message : String(err));
    } finally {
      setTestingUrl(false);
    }
  }

  async function handleLogin(e: React.FormEvent) {
    e.preventDefault();
    setErrorMsg('');
    setInfoMsg('');

    if (!webAppUrl) {
      setShowUrlSetup(true);
      setErrorMsg('Isi dan simpan Alamat Server Apps Script (/exec) terlebih dahulu.');
      return;
    }
    if (!email.trim() || !pin.trim()) {
      setErrorMsg('Email Google dan PIN Akses wajib diisi.');
      return;
    }

    setLoggingIn(true);
    try {
      const res = await loginWithEmailPin(webAppUrl, email.trim(), pin.trim());
      setActiveUser(res.user);
      setPin('');
    } catch (err) {
      setErrorMsg(err instanceof Error ? err.message : String(err));
    } finally {
      setLoggingIn(false);
    }
  }

  async function handleLogout() {
    if (webAppUrl) {
      await logoutSession(webAppUrl);
    } else {
      saveStoredSessionToken('');
    }
    setActiveUser(null);
  }

  async function copyTeacherShareLink() {
    if (!webAppUrl) return;
    const shareUrl = buildTeacherShareUrl(webAppUrl);
    try {
      await navigator.clipboard.writeText(shareUrl);
      setCopiedShareLink(true);
      setTimeout(() => setCopiedShareLink(false), 2400);
    } catch {
      setInfoMsg(`Bagikan tautan ini ke HP / grup guru: ${shareUrl}`);
    }
  }

  if (showGuide) {
    return (
      <div className="min-h-screen bg-slate-50">
        <SetupWorkbench onBack={() => setShowGuide(false)} backLabel="Kembali ke Halaman Masuk" />
      </div>
    );
  }

  if (checkingSession) {
    return (
      <div className="min-h-screen bg-slate-50 flex items-center justify-center p-4">
        <div className="bg-white border border-slate-200 rounded-xl p-6 max-w-sm w-full text-center space-y-2.5">
          <img
            src="./logo-smp-naa.png"
            alt="Logo SMP Nurul Abror Al-Robbaniyin"
            className="w-14 h-14 mx-auto object-contain"
          />
          <Loader2 className="w-5 h-5 text-emerald-700 animate-spin mx-auto" />
          <div className="text-sm font-bold text-slate-900">Memeriksa Sesi Portal...</div>
          <div className="text-xs text-slate-500">Menghubungkan ke Spreadsheet sekolah.</div>
        </div>
      </div>
    );
  }

  if (activeUser && webAppUrl) {
    return (
      <PortalWorkspace
        webAppUrl={webAppUrl}
        initialUser={activeUser}
        onLogout={() => void handleLogout()}
      />
    );
  }

  return (
    <div className="min-h-screen bg-slate-50 flex flex-col justify-between p-4">
      <div className="max-w-md w-full mx-auto my-auto space-y-4 py-6">
        <div className="text-center space-y-1">
          <img
            src="./logo-smp-naa.png"
            alt="Logo SMP Nurul Abror Al-Robbaniyin"
            className="w-20 h-20 mx-auto object-contain mb-2"
          />
          <div className="text-xs font-semibold tracking-wide text-emerald-800 uppercase">
            Yayasan Pondok Pesantren Nurul Abror Al-Robbaniyin
          </div>
          <h1 className="text-xl sm:text-2xl font-bold text-slate-900">
            Sistem Administrasi Sekolah
          </h1>
          <p className="text-xs sm:text-sm text-slate-600">
            SMP Nurul Abror Al-Robbaniyin · Alasbuluh Wongsorejo Banyuwangi
          </p>
        </div>

        <div className="bg-white border border-slate-200 rounded-2xl p-5 sm:p-6 shadow-sm space-y-5">
          {/* Status Koneksi Server */}
          <div className="flex flex-wrap items-center justify-between gap-2 pb-3 border-b border-slate-200">
            <div className="flex items-center gap-2 text-xs">
              {webAppUrl ? (
                <>
                  <CheckCircle2 className="w-4 h-4 text-emerald-700 shrink-0" />
                  <span className="text-slate-700 font-medium">Server Apps Script terhubung</span>
                </>
              ) : (
                <>
                  <Link2 className="w-4 h-4 text-amber-600 shrink-0" />
                  <span className="text-amber-800 font-medium">Server Apps Script belum dihubungkan</span>
                </>
              )}
            </div>
            <div className="flex items-center gap-2.5 shrink-0">
              {webAppUrl && (
                <button
                  type="button"
                  onClick={copyTeacherShareLink}
                  className="text-xs font-semibold text-slate-700 hover:text-emerald-800 hover:underline cursor-pointer"
                >
                  {copiedShareLink ? 'Link HP Tersalin!' : 'Salin Link untuk HP'}
                </button>
              )}
              <button
                type="button"
                onClick={() => setShowUrlSetup((v) => !v)}
                className="text-xs font-semibold text-emerald-700 hover:underline cursor-pointer"
              >
                {showUrlSetup ? 'Tutup' : webAppUrl ? 'Ganti URL' : 'Atur URL'}
              </button>
            </div>
          </div>

          {/* Panel Pengaturan URL Apps Script */}
          {showUrlSetup && (
            <div className="bg-slate-50 border border-slate-200 rounded-xl p-3.5 space-y-2.5">
              <label className="block text-xs font-semibold text-slate-700">
                Alamat Web App Google Apps Script (<code className="font-mono">/exec</code>)
              </label>
              <input
                type="url"
                value={urlDraft}
                onChange={(e) => setUrlDraft(e.target.value)}
                placeholder="https://script.google.com/macros/s/.../exec"
                className="w-full px-3 py-2 text-xs font-mono bg-white border border-slate-300 rounded-lg focus:outline-none focus:ring-2 focus:ring-emerald-600"
              />
              <div className="flex flex-wrap gap-2">
                <button
                  type="button"
                  onClick={handleTestAndSaveUrl}
                  disabled={testingUrl}
                  className="flex-1 py-2 px-3 text-xs font-semibold text-white bg-emerald-700 rounded-lg hover:bg-emerald-800 disabled:opacity-60 cursor-pointer"
                >
                  {testingUrl ? 'Menguji Koneksi...' : 'Uji & Simpan Alamat Server'}
                </button>
                {webAppUrl && (
                  <button
                    type="button"
                    onClick={copyTeacherShareLink}
                    className="py-2 px-3 text-xs font-semibold text-slate-700 bg-white border border-slate-300 rounded-lg hover:bg-slate-100 cursor-pointer"
                  >
                    {copiedShareLink ? 'Link Guru Tersalin' : 'Salin Link untuk Guru'}
                  </button>
                )}
              </div>
            </div>
          )}

          {errorMsg && (
            <div className="bg-red-50 border border-red-200 text-red-800 text-xs rounded-lg p-3 leading-relaxed">
              {errorMsg}
            </div>
          )}

          {infoMsg && (
            <div className="bg-emerald-50 border border-emerald-200 text-emerald-900 text-xs rounded-lg p-3 leading-relaxed">
              {infoMsg}
            </div>
          )}

          {/* Form Login Email + PIN */}
          <form onSubmit={handleLogin} className="space-y-4">
            <div>
              <label htmlFor="loginEmail" className="block text-xs font-semibold text-slate-700 mb-1">
                Email Google Terdaftar (Sheet Pengguna)
              </label>
              <input
                id="loginEmail"
                type="email"
                required
                value={email}
                onChange={(e) => setEmail(e.target.value)}
                placeholder="nama@gmail.com"
                className="w-full px-3.5 py-2.5 text-sm border border-slate-300 rounded-lg focus:outline-none focus:ring-2 focus:ring-emerald-600"
              />
            </div>

            <div>
              <label htmlFor="loginPin" className="block text-xs font-semibold text-slate-700 mb-1">
                PIN Akses Sekolah
              </label>
              <div className="relative">
                <KeyRound className="w-4 h-4 text-slate-400 absolute left-3 top-3" />
                <input
                  id="loginPin"
                  type="password"
                  required
                  value={pin}
                  onChange={(e) => setPin(e.target.value)}
                  placeholder="Masukkan PIN peran Anda"
                  className="w-full pl-9 pr-3.5 py-2.5 text-sm border border-slate-300 rounded-lg focus:outline-none focus:ring-2 focus:ring-emerald-600"
                />
              </div>
            </div>

            <button
              type="submit"
              disabled={loggingIn}
              className="w-full py-2.5 px-4 text-sm font-semibold text-white bg-emerald-700 rounded-lg hover:bg-emerald-800 disabled:opacity-60 cursor-pointer"
            >
              {loggingIn ? 'Memeriksa Akun...' : 'Masuk ke Portal'}
            </button>
          </form>

          <div className="pt-3 border-t border-slate-200 flex items-center justify-between gap-2 text-xs text-slate-500">
            <span className="inline-flex items-center gap-1">
              <ShieldCheck className="w-3.5 h-3.5 text-emerald-700" />
              Akses bertoken aman per peran
            </span>
            <button
              type="button"
              onClick={() => setShowGuide(true)}
              className="inline-flex items-center gap-1 font-semibold text-emerald-800 hover:underline cursor-pointer"
            >
              <BookOpen className="w-3.5 h-3.5" />
              Panduan &amp; Kode Code.gs
            </button>
          </div>
        </div>
      </div>

      <footer className="text-center text-xs text-slate-400 py-2">
        SMP Nurul Abror Al-Robbaniyin · Tahap 1 Web Statis GitHub + Google Sheets
      </footer>
    </div>
  );
}
