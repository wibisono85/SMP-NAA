export type PortalRole = 'Admin/TU' | 'Kepala Sekolah' | 'Guru' | 'Operator Kesiswaan';

export interface UserSession {
  id: string;
  email: string;
  nama: string;
  peran: PortalRole;
  kelasDiampu: string;
  mapelDiampu: string;
  statusAktif: string;
}

export interface DashboardResponse {
  user: UserSession;
  tahunAjaranAktif: {
    Tahun_Ajaran: string;
    Semester: string;
  } | null;
  todayISO: string;
  stats: {
    totalSiswaAktif: number;
    totalPutra: number;
    totalPutri: number;
    totalNonAktif: number;
    totalKelas: number;
    absensiHariIniTercatat: number;
  };
  kelasList: string[];
}

export interface StudentRecord {
  NO_Induk: string;
  NISN: string;
  Nama_Lengkap: string;
  JK: string;
  Tempat_Lahir: string;
  Tanggal_Lahir: string;
  Kelas_Saat_Ini: string;
  Status_Siswa: string;
  Tahun_Masuk: string;
  Nama_Wali: string;
  Kontak_Wali: string;
  Alamat_Ringkas?: string;
  Divisi: string;
  NIK?: string;
  NO_KK?: string;
  Asal_Sekolah?: string;
}

export type AttendanceStatus = 'Hadir' | 'Sakit' | 'Izin' | 'Izin Pondok' | 'Alpa';

export interface DailyAttendanceRow {
  NO_Induk: string;
  Nama_Siswa: string;
  JK: string;
  Status_Kehadiran: AttendanceStatus;
  Keterangan: string;
  sudahTersimpan: boolean;
}

export interface MonthlyRecapRow {
  NO_Induk: string;
  Nama_Lengkap: string;
  Kelas: string;
  JK: string;
  H: number;
  S: number;
  I: number;
  IP: number;
  A: number;
  Total: number;
  Persentase: number;
}

export interface TeacherAttendanceLog {
  id: string;
  timestamp: string;
  tanggal: string;
  hari: string;
  nama: string;
  jabatan: string;
  mapelHariIni: string;
  jamDatang: string;
  status: string;
  keterangan: string;
}

export interface GuruStafRow {
  ID_Guru: string;
  Kode_Guru: string;
  Nama_Lengkap: string;
  Jabatan: string;
  Peran_Presensi: string;
  Mapel_Utama: string;
  No_HP?: string;
  Email_Google?: string;
  Status_Aktif: string;
}

export interface UserAccountRow {
  ID_Pengguna: string;
  Email_Google: string;
  Nama_Lengkap: string;
  Peran: PortalRole;
  Kelas_Diampu: string;
  Mapel_Diampu: string;
  Status_Aktif: string;
  Terakhir_Login?: string;
}

export interface ActivityLogRow {
  ID_Log: string;
  Waktu: string;
  Email_Pengguna: string;
  Nama_Pengguna: string;
  Peran: string;
  Aksi: string;
  Target_Sheet: string;
  ID_Data: string;
  Ringkasan_Perubahan: string;
}
