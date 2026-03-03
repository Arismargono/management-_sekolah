// Type definitions for School Management System

export type Gender = 'Laki-laki' | 'Perempuan';
export type Religion = 'Islam' | 'Kristen' | 'Katolik' | 'Hindu' | 'Buddha' | 'Konghucu';
export type TeacherStatus = 'ASN' | 'PPPK' | 'PPPK PW' | 'Guru Tamu';
export type EmployeeStatus = 'PNS' | 'PPPK PW' | 'Kontrak';
export type Major = 'IPA' | 'IPS' | 'UMUM';
export type AttendanceStatus = 'Hadir' | 'Ijin' | 'Sakit' | 'Alpha';
export type UserRole = 'admin' | 'visitor';

// Teacher data
export interface Teacher {
  id: string;
  nip: string;
  nama: string;
  jabatan: string;
  gol: string;
  status: TeacherStatus;
  jenisKelamin: Gender;
  agama: Religion;
  mataPelajaran: string;
}

// Employee data
export interface Employee {
  id: string;
  nama: string;
  nip: string;
  jabatan: string;
  gol: string;
  status: EmployeeStatus;
  jenisKelamin: Gender;
  agama: Religion;
  statusAktif: boolean;
}

// Student data
export interface Student {
  id: string;
  nis: string;
  namaSiswa: string;
  kelas: string;
}

// Class data
export interface ClassRoom {
  id: string;
  kelas: string;
  Jurusan: Major;
  kapasitas: number;
  waliKelas: string;
}

// Attendance data
export interface Attendance {
  id: string;
  namaSiswa: string;
  kelas: string;
  tanggal: string;
  keterangan: AttendanceStatus;
}

// Achievement data
export interface Achievement {
  id: string;
  namaSiswa: string;
  kelas: string;
  jenisPrestasi: string;
  tingkat: 'Sekolah' | 'Kabupaten' | 'Provinsi' | 'Nasional' | 'Internasional';
  namaPrestasi: string;
  tahun: string;
}

// Agenda data
export interface Agenda {
  id: string;
  namaAgenda: string;
  tanggal: string;
  waktu: string;
  tempat: string;
  deskripsi: string;
  penanggungJawab: string;
}

// App state
export interface AppState {
  teachers: Teacher[];
  employees: Employee[];
  students: Student[];
  classes: ClassRoom[];
  attendances: Attendance[];
  achievements: Achievement[];
  agendas: Agenda[];
  isLoggedIn: boolean;
  userRole: UserRole;
}

// Backup data
export interface BackupData {
  version: string;
  exportDate: string;
  data: AppState;
}
