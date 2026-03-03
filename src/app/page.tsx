"use client";

import { useState, useEffect } from "react";
import * as XLSX from "xlsx";
import {
  Teacher,
  Employee,
  Student,
  ClassRoom,
  Attendance,
  Achievement,
  Agenda,
  UserRole,
  TeacherStatus,
  EmployeeStatus,
  Gender,
  Religion,
  Major,
  AttendanceStatus,
} from "@/types";

// Sample data
const initialTeachers: Teacher[] = [
  { id: "1", nip: "196501011990031001", nama: "Dr. Ahmad Syahrir, M.Pd", jabatan: "Kepala Sekolah", gol: "IV/d", status: "ASN", jenisKelamin: "Laki-laki", agama: "Islam", mataPelajaran: "Pendidikan Kewarganegaraan" },
  { id: "2", nip: "196503151992031002", nama: " Dra. Hj. Siti Rohmah", jabatan: "Waka Kurikulum", gol: "IV/c", status: "ASN", jenisKelamin: "Perempuan", agama: "Islam", mataPelajaran: "Bahasa Indonesia" },
  { id: "3", nip: "197005151998031003", nama: "Joko Prasetyo, S.Pd, M.Si", jabatan: "Waka Kesiswaan", gol: "IV/b", status: "ASN", jenisKelamin: "Laki-laki", agama: "Islam", mataPelajaran: "Matematika" },
  { id: "4", nip: "198507152005012001", nama: "Diana Putri, S.Pd", jabatan: "Guru", gol: "III/d", status: "PPPK", jenisKelamin: "Perempuan", agama: "Islam", mataPelajaran: "Fisika" },
  { id: "5", nip: "199001202019031001", nama: "Budi Santoso, S.Pd", jabatan: "Guru", gol: "III/c", status: "PPPK PW", jenisKelamin: "Laki-laki", agama: "Kristen", mataPelajaran: "Kimia" },
];

const initialEmployees: Employee[] = [
  { id: "1", nama: "Haris Suprapto", nip: "196807151992031001", jabatan: "Tata Usaha", gol: "III/a", status: "PNS", jenisKelamin: "Laki-laki", agama: "Islam", statusAktif: true },
  { id: "2", nama: "Siti Aminah", nip: "197505252000032001", jabatan: "Tata Usaha", gol: "III/b", status: "PNS", jenisKelamin: "Perempuan", agama: "Islam", statusAktif: true },
  { id: "3", nama: "Wati Sri Rahayu", nip: "199205152019002001", jabatan: "Pembantu TU", gol: "II/c", status: "PPPK PW", jenisKelamin: "Perempuan", agama: "Katolik", statusAktif: true },
];

const initialStudents: Student[] = [
  { id: "1", nis: "12345", namaSiswa: "Ahmad Fauzi", kelas: "X IPA 1" },
  { id: "2", nis: "12346", namaSiswa: "Siti Nurhaliza", kelas: "X IPA 1" },
  { id: "3", nis: "12347", namaSiswa: "Budi Santoso", kelas: "X IPS 1" },
  { id: "4", nis: "12348", namaSiswa: "Dewi Lestari", kelas: "XI IPA 2" },
  { id: "5", nis: "12349", namaSiswa: "Rendi Pratama", kelas: "XI IPS 2" },
  { id: "6", nis: "12350", namaSiswa: "Nisa Khoirunnisa", kelas: "XII IPA 1" },
  { id: "7", nis: "12351", namaSiswa: "Fajar Nugroho", kelas: "XII IPS 1" },
];

const initialClasses: ClassRoom[] = [
  { id: "1", kelas: "X IPA 1", Jurusan: "IPA", kapasitas: 32, waliKelas: "Diana Putri, S.Pd" },
  { id: "2", kelas: "X IPA 2", Jurusan: "IPA", kapasitas: 32, waliKelas: "Budi Santoso, S.Pd" },
  { id: "3", kelas: "X IPS 1", Jurusan: "IPS", kapasitas: 30, waliKelas: "Joko Prasetyo, S.Pd, M.Si" },
  { id: "4", kelas: "XI IPA 1", Jurusan: "IPA", kapasitas: 32, waliKelas: "Dra. Hj. Siti Rohmah" },
  { id: "5", kelas: "XI IPA 2", Jurusan: "IPA", kapasitas: 32, waliKelas: "" },
  { id: "6", kelas: "XI IPS 1", Jurusan: "IPS", kapasitas: 30, waliKelas: "" },
  { id: "7", kelas: "XII IPA 1", Jurusan: "IPA", kapasitas: 32, waliKelas: "Dr. Ahmad Syahrir, M.Pd" },
  { id: "8", kelas: "XII IPS 1", Jurusan: "IPS", kapasitas: 30, waliKelas: "" },
];

const initialAttendances: Attendance[] = [
  { id: "1", namaSiswa: "Ahmad Fauzi", kelas: "X IPA 1", tanggal: "2026-03-03", keterangan: "Hadir" },
  { id: "2", namaSiswa: "Siti Nurhaliza", kelas: "X IPA 1", tanggal: "2026-03-03", keterangan: "Hadir" },
  { id: "3", namaSiswa: "Budi Santoso", kelas: "X IPS 1", tanggal: "2026-03-03", keterangan: "Ijin" },
  { id: "4", namaSiswa: "Dewi Lestari", kelas: "XI IPA 2", tanggal: "2026-03-03", keterangan: "Sakit" },
  { id: "5", namaSiswa: "Rendi Pratama", kelas: "XI IPS 2", tanggal: "2026-03-03", keterangan: "Alpha" },
];

const initialAchievements: Achievement[] = [
  { id: "1", namaSiswa: "Ahmad Fauzi", kelas: "X IPA 1", jenisPrestasi: "Akademik", tingkat: "Kabupaten", namaPrestasi: "Juara 1 Lomba Matematika", tahun: "2025" },
  { id: "2", namaSiswa: "Siti Nurhaliza", kelas: "X IPA 1", jenisPrestasi: "Olahraga", tingkat: "Provinsi", namaPrestasi: "Juara 2 Tenis Meja", tahun: "2025" },
  { id: "3", namaSiswa: "Dewi Lestari", kelas: "XI IPA 2", jenisPrestasi: "Seni", tingkat: "Nasional", namaPrestasi: "Juara 1 Pidato Bahasa Inggris", tahun: "2024" },
];

const initialAgendas: Agenda[] = [
  { id: "1", namaAgenda: "Ujian Tengah Semester", tanggal: "2026-03-15", waktu: "07:00 - 12:00", tempat: "Semua Ruang Kelas", deskripsi: "Ujian Tengah Semester Ganjil 2025/2026", penanggungJawab: "Waka Kurikulum" },
  { id: "2", namaAgenda: "Pentas Seni", tanggal: "2026-03-20", waktu: "08:00 - 14:00", tempat: "Aula", deskripsi: "Pentas Seni dan Budaya", penanggungJawab: "Waka Kesiswaan" },
  { id: "3", namaAgenda: "Raport Tengah Semester", tanggal: "2026-03-25", waktu: "07:00 - 16:00", tempat: "Ruang Kelas", deskripsi: "Pembagian Raport Tengah Semester", penanggungJawab: "Waka Kurikulum" },
];

type TabType = "dashboard" | "teachers" | "employees" | "students" | "classes" | "attendance" | "achievements" | "agenda" | "backup";

// Utility function for generating IDs - placed outside component
const generateId = (): string => {
  return `${Date.now()}-${Math.random().toString(36).substring(2, 11)}`;
};

// Utility function to download Excel template
const downloadExcelTemplate = (data: any[], filename: string) => {
  const worksheet = XLSX.utils.json_to_sheet(data);
  const workbook = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(workbook, worksheet, "Data");
  XLSX.writeFile(workbook, filename);
};

export default function Home() {
  const [activeTab, setActiveTab] = useState<TabType>("dashboard");
  const [isLoggedIn, setIsLoggedIn] = useState(false);
  const [userRole, setUserRole] = useState<UserRole>("visitor");
  const [showLoginModal, setShowLoginModal] = useState(false);
  const [loginForm, setLoginForm] = useState({ username: "", password: "" });
  const [loginError, setLoginError] = useState("");

  // Data states
  const [teachers, setTeachers] = useState<Teacher[]>(initialTeachers);
  const [employees, setEmployees] = useState<Employee[]>(initialEmployees);
  const [students, setStudents] = useState<Student[]>(initialStudents);
  const [classes, setClasses] = useState<ClassRoom[]>(initialClasses);
  const [attendances, setAttendances] = useState<Attendance[]>(initialAttendances);
  const [achievements, setAchievements] = useState<Achievement[]>(initialAchievements);
  const [agendas, setAgendas] = useState<Agenda[]>(initialAgendas);

  // Form states
  const [showAddForm, setShowAddForm] = useState(false);
  const [editingItem, setEditingItem] = useState<any>(null);
  const [formData, setFormData] = useState<any>({});
  const [showImportModal, setShowImportModal] = useState(false);
  const [importType, setImportType] = useState<string>("");

  const isAdmin = userRole === "admin";

  const handleLogin = (e: React.FormEvent) => {
    e.preventDefault();
    if (loginForm.username === "admin" && loginForm.password === "admin123") {
      setIsLoggedIn(true);
      setUserRole("admin");
      setShowLoginModal(false);
      setLoginError("");
      setLoginForm({ username: "", password: "" });
    } else {
      setLoginError("Username atau password salah!");
    }
  };

  const handleLogout = () => {
    setIsLoggedIn(false);
    setUserRole("visitor");
  };

  const handleBackup = () => {
    const backupData = {
      version: "1.0",
      exportDate: new Date().toISOString(),
      data: {
        teachers,
        employees,
        students,
        classes,
        attendances,
        achievements,
        agendas,
        isLoggedIn,
        userRole,
      },
    };
    const blob = new Blob([JSON.stringify(backupData, null, 2)], { type: "application/json" });
    const url = URL.createObjectURL(blob);
    const a = document.createElement("a");
    a.href = url;
    a.download = `backup-sma6surakarta-${new Date().toISOString().split("T")[0]}.json`;
    a.click();
    URL.revokeObjectURL(url);
  };

  const handleRestore = (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (file) {
      const reader = new FileReader();
      reader.onload = (event) => {
        try {
          const data = JSON.parse(event.target?.result as string);
          if (data.data) {
            setTeachers(data.data.teachers || []);
            setEmployees(data.data.employees || []);
            setStudents(data.data.students || []);
            setClasses(data.data.classes || []);
            setAttendances(data.data.attendances || []);
            setAchievements(data.data.achievements || []);
            setAgendas(data.data.agendas || []);
            alert("Data berhasil dipulihkan!");
          }
        } catch {
          alert("File backup tidak valid!");
        }
      };
      reader.readAsText(file);
    }
  };

  const handleImport = (e: React.ChangeEvent<HTMLInputElement>, type: string) => {
    const file = e.target.files?.[0];
    if (file) {
      // Check file extension before reading
      if (file.name.endsWith(".xlsx") || file.name.endsWith(".xls")) {
        // Excel file - read as ArrayBuffer
        const reader = new FileReader();
        reader.onload = (event) => {
          try {
            const data = new Uint8Array(event.target?.result as ArrayBuffer);
            const workbook = XLSX.read(data, { type: "array" });
            const firstSheetName = workbook.SheetNames[0];
            const worksheet = workbook.Sheets[firstSheetName];
            const importData: any[] = XLSX.utils.sheet_to_json(worksheet);
            
            if (!importData || importData.length === 0) {
              alert("File Excel kosong atau tidak valid!");
              return;
            }
            
            switch (type) {
              case "teacher":
                const newTeachers = importData.map((item: any, index: number) => ({
                  ...item,
                  id: item.id || `${Date.now()}-${index}`,
                }));
                setTeachers([...teachers, ...newTeachers]);
                alert(`Berhasil mengimpor ${newTeachers.length} data guru`);
                break;
              case "employee":
                const newEmployees = importData.map((item: any, index: number) => ({
                  ...item,
                  id: item.id || `${Date.now()}-${index}`,
                }));
                setEmployees([...employees, ...newEmployees]);
                alert(`Berhasil mengimpor ${newEmployees.length} data karyawan`);
                break;
              case "student":
                const newStudents = importData.map((item: any, index: number) => ({
                  ...item,
                  id: item.id || `${Date.now()}-${index}`,
                }));
                setStudents([...students, ...newStudents]);
                alert(`Berhasil mengimpor ${newStudents.length} data siswa`);
                break;
              case "class":
                const newClasses = importData.map((item: any, index: number) => ({
                  ...item,
                  id: item.id || `${Date.now()}-${index}`,
                }));
                setClasses([...classes, ...newClasses]);
                alert(`Berhasil mengimpor ${newClasses.length} data kelas`);
                break;
            }
            setShowImportModal(false);
          } catch {
            alert("File Excel tidak valid!");
          }
        };
        reader.readAsArrayBuffer(file);
      } else {
        // JSON file - read as text
        const reader = new FileReader();
        reader.onload = (event) => {
          try {
            const data = JSON.parse(event.target?.result as string);
            const importData = Array.isArray(data) ? data : (data.data || []);
            
            if (!Array.isArray(importData)) {
              alert("Format file tidak valid!");
              return;
            }
            
            switch (type) {
              case "teacher":
                const newTeachers = importData.map((item: any, index: number) => ({
                  ...item,
                  id: item.id || `${Date.now()}-${index}`,
                }));
                setTeachers([...teachers, ...newTeachers]);
                alert(`Berhasil mengimpor ${newTeachers.length} data guru`);
                break;
              case "employee":
                const newEmployees = importData.map((item: any, index: number) => ({
                  ...item,
                  id: item.id || `${Date.now()}-${index}`,
                }));
                setEmployees([...employees, ...newEmployees]);
                alert(`Berhasil mengimpor ${newEmployees.length} data karyawan`);
                break;
              case "student":
                const newStudents = importData.map((item: any, index: number) => ({
                  ...item,
                  id: item.id || `${Date.now()}-${index}`,
                }));
                setStudents([...students, ...newStudents]);
                alert(`Berhasil mengimpor ${newStudents.length} data siswa`);
                break;
              case "class":
                const newClasses = importData.map((item: any, index: number) => ({
                  ...item,
                  id: item.id || `${Date.now()}-${index}`,
                }));
                setClasses([...classes, ...newClasses]);
                alert(`Berhasil mengimpor ${newClasses.length} data kelas`);
                break;
            }
            setShowImportModal(false);
          } catch {
            alert("File JSON tidak valid!");
          }
        };
        reader.readAsText(file);
      }
    }
  };


  const handleAdd = (type: string) => {
    const newItem = { ...formData, id: generateId() };
    switch (type) {
      case "teacher": setTeachers([...teachers, newItem]); break;
      case "employee": setEmployees([...employees, newItem]); break;
      case "student": setStudents([...students, newItem]); break;
      case "class": setClasses([...classes, newItem]); break;
      case "attendance": setAttendances([...attendances, newItem]); break;
      case "achievement": setAchievements([...achievements, newItem]); break;
      case "agenda": setAgendas([...agendas, newItem]); break;
    }
    setShowAddForm(false);
    setFormData({});
  };

  const handleEdit = (type: string) => {
    switch (type) {
      case "teacher": setTeachers(teachers.map(t => t.id === editingItem.id ? editingItem : t)); break;
      case "employee": setEmployees(employees.map(e => e.id === editingItem.id ? editingItem : e)); break;
      case "student": setStudents(students.map(s => s.id === editingItem.id ? editingItem : s)); break;
      case "class": setClasses(classes.map(c => c.id === editingItem.id ? editingItem : c)); break;
      case "attendance": setAttendances(attendances.map(a => a.id === editingItem.id ? editingItem : a)); break;
      case "achievement": setAchievements(achievements.map(a => a.id === editingItem.id ? editingItem : a)); break;
      case "agenda": setAgendas(agendas.map(a => a.id === editingItem.id ? editingItem : a)); break;
    }
    setEditingItem(null);
    setFormData({});
  };

  const handleDelete = (type: string, id: string) => {
    if (!confirm("Apakah Anda yakin ingin menghapus data ini?")) return;
    switch (type) {
      case "teacher": setTeachers(teachers.filter(t => t.id !== id)); break;
      case "employee": setEmployees(employees.filter(e => e.id !== id)); break;
      case "student": setStudents(students.filter(s => s.id !== id)); break;
      case "class": setClasses(classes.filter(c => c.id !== id)); break;
      case "attendance": setAttendances(attendances.filter(a => a.id !== id)); break;
      case "achievement": setAchievements(achievements.filter(a => a.id !== id)); break;
      case "agenda": setAgendas(agendas.filter(a => a.id !== id)); break;
    }
  };

  const renderForm = (type: string) => {
    const commonFields = (
      <div className="grid grid-cols-1 md:grid-cols-2 gap-4">
        {Object.keys(formData).filter(k => k !== "id").map((key) => (
          <div key={key}>
            <label className="block text-sm font-medium text-gray-700 mb-1 capitalize">
              {key.replace(/([A-Z])/g, " $1").trim()}
            </label>
            {key === "jenisKelamin" || key === "agama" || key === "status" || key === "Jurusan" || key === "keterangan" || key === "tingkat" ? (
              <select
                className="w-full px-3 py-2 border border-gray-300 rounded-lg focus:ring-2 focus:ring-blue-500 focus:border-transparent"
                value={formData[key]}
                onChange={(e) => setFormData({ ...formData, [key]: e.target.value })}
              >
                {key === "jenisKelamin" && ["Laki-laki", "Perempuan"].map((v) => <option key={v} value={v}>{v}</option>)}
                {key === "agama" && ["Islam", "Kristen", "Katolik", "Hindu", "Buddha", "Konghucu"].map((v) => <option key={v} value={v}>{v}</option>)}
                {key === "status" && (type === "teacher" ? ["ASN", "PPPK", "PPPK PW", "Guru Tamu"] : ["PNS", "PPPK PW", "Kontrak"]).map((v) => <option key={v} value={v}>{v}</option>)}
                {key === "Jurusan" && ["IPA", "IPS", "UMUM"].map((v) => <option key={v} value={v}>{v}</option>)}
                {key === "keterangan" && ["Hadir", "Ijin", "Sakit", "Alpha"].map((v) => <option key={v} value={v}>{v}</option>)}
                {key === "tingkat" && ["Sekolah", "Kabupaten", "Provinsi", "Nasional", "Internasional"].map((v) => <option key={v} value={v}>{v}</option>)}
              </select>
            ) : (
              <input
                type={key === "tanggal" || key === "tahun" ? "date" : "text"}
                className="w-full px-3 py-2 border border-gray-300 rounded-lg focus:ring-2 focus:ring-blue-500 focus:border-transparent"
                value={formData[key] || ""}
                onChange={(e) => setFormData({ ...formData, [key]: e.target.value })}
              />
            )}
          </div>
        ))}
      </div>
    );

    return (
      <div className="bg-white p-6 rounded-lg shadow-lg">
        <h3 className="text-lg font-semibold mb-4">{editingItem ? "Edit" : "Tambah"} Data</h3>
        {commonFields}
        <div className="flex gap-2 mt-4">
          <button
            onClick={() => editingItem ? handleEdit(type) : handleAdd(type)}
            className="px-4 py-2 bg-blue-600 text-white rounded-lg hover:bg-blue-700"
          >
            {editingItem ? "Simpan" : "Tambah"}
          </button>
          <button
            onClick={() => { setShowAddForm(false); setEditingItem(null); setFormData({}); }}
            className="px-4 py-2 bg-gray-300 text-gray-700 rounded-lg hover:bg-gray-400"
          >
            Batal
          </button>
        </div>
      </div>
    );
  };

  const renderDashboard = () => (
    <div className="space-y-6">
      <div className="grid grid-cols-2 md:grid-cols-4 gap-4">
        <div className="bg-gradient-to-r from-blue-500 to-blue-600 p-6 rounded-xl text-white">
          <div className="text-3xl font-bold">{teachers.length}</div>
          <div className="text-sm opacity-90">Data Guru</div>
        </div>
        <div className="bg-gradient-to-r from-green-500 to-green-600 p-6 rounded-xl text-white">
          <div className="text-3xl font-bold">{employees.length}</div>
          <div className="text-sm opacity-90">Data Karyawan</div>
        </div>
        <div className="bg-gradient-to-r from-purple-500 to-purple-600 p-6 rounded-xl text-white">
          <div className="text-3xl font-bold">{students.length}</div>
          <div className="text-sm opacity-90">Data Siswa</div>
        </div>
        <div className="bg-gradient-to-r from-orange-500 to-orange-600 p-6 rounded-xl text-white">
          <div className="text-3xl font-bold">{classes.length}</div>
          <div className="text-sm opacity-90">Data Kelas</div>
        </div>
      </div>

      <div className="grid grid-cols-1 md:grid-cols-2 gap-6">
        <div className="bg-white p-6 rounded-xl shadow-md">
          <h3 className="text-lg font-semibold mb-4">Absensi Hari Ini</h3>
          <div className="space-y-2">
            {attendances.slice(0, 5).map((a) => (
              <div key={a.id} className="flex justify-between items-center p-2 bg-gray-50 rounded">
                <span>{a.namaSiswa}</span>
                <span className={`px-2 py-1 rounded text-xs ${
                  a.keterangan === "Hadir" ? "bg-green-100 text-green-700" :
                  a.keterangan === "Ijin" ? "bg-yellow-100 text-yellow-700" :
                  a.keterangan === "Sakit" ? "bg-orange-100 text-orange-700" :
                  "bg-red-100 text-red-700"
                }`}>{a.keterangan}</span>
              </div>
            ))}
          </div>
        </div>

        <div className="bg-white p-6 rounded-xl shadow-md">
          <h3 className="text-lg font-semibold mb-4">Agenda Mendatang</h3>
          <div className="space-y-2">
            {agendas.slice(0, 5).map((ag) => (
              <div key={ag.id} className="p-3 bg-gray-50 rounded">
                <div className="font-medium">{ag.namaAgenda}</div>
                <div className="text-sm text-gray-500">{ag.tanggal} - {ag.tempat}</div>
              </div>
            ))}
          </div>
        </div>
      </div>

      <div className="bg-white p-6 rounded-xl shadow-md">
        <h3 className="text-lg font-semibold mb-4">Prestasi Terbaru</h3>
        <div className="grid grid-cols-1 md:grid-cols-3 gap-4">
          {achievements.slice(0, 3).map((ach) => (
            <div key={ach.id} className="p-4 bg-gradient-to-br from-yellow-50 to-orange-50 rounded-lg border border-yellow-200">
              <div className="font-medium">{ach.namaPrestasi}</div>
              <div className="text-sm text-gray-600">{ach.namaSiswa}</div>
              <div className="text-xs text-gray-500 mt-1">{ach.tingkat} - {ach.tahun}</div>
            </div>
          ))}
        </div>
      </div>
    </div>
  );

  const renderTeachers = () => (
    <div className="space-y-4">
      <div className="flex justify-between items-center">
        <h2 className="text-2xl font-bold">Data Guru</h2>
        {isAdmin && (
          <div className="flex gap-2">
            <button 
              onClick={() => {
                const template = [
                  { nip: "123456789012345678", nama: "Contoh Guru", jabatan: "Guru", gol: "III/d", status: "ASN", jenisKelamin: "Laki-laki", agama: "Islam", mataPelajaran: "Matematika" }
                ];
                downloadExcelTemplate(template, "template_guru.xlsx");
              }}
              className="px-3 py-2 bg-gray-600 text-white rounded-lg hover:bg-gray-700"
            >
              📄 Template
            </button>
            <label 
              onClick={() => { setImportType("teacher"); setShowImportModal(true); }}
              className="px-4 py-2 bg-green-600 text-white rounded-lg hover:bg-green-700 cursor-pointer"
            >
              📥 Import
            </label>
            <button onClick={() => { setShowAddForm(true); setFormData({ nip: "", nama: "", jabatan: "", gol: "", status: "ASN", jenisKelamin: "Laki-laki", agama: "Islam", mataPelajaran: "" }); }} className="px-4 py-2 bg-blue-600 text-white rounded-lg hover:bg-blue-700">
              + Tambah Guru
            </button>
          </div>
        )}
      </div>
      {showAddForm && renderForm("teacher")}
      <div className="overflow-x-auto bg-white rounded-lg shadow">
        <table className="w-full text-sm">
          <thead className="bg-gray-100">
            <tr>
              <th className="px-4 py-3 text-left">NIP</th>
              <th className="px-4 py-3 text-left">Nama</th>
              <th className="px-4 py-3 text-left">Jabatan</th>
              <th className="px-4 py-3 text-left">Gol</th>
              <th className="px-4 py-3 text-left">Status</th>
              <th className="px-4 py-3 text-left">JK</th>
              <th className="px-4 py-3 text-left">Agama</th>
              <th className="px-4 py-3 text-left">Mapel</th>
              {isAdmin && <th className="px-4 py-3">Aksi</th>}
            </tr>
          </thead>
          <tbody>
            {teachers.map((t) => (
              <tr key={t.id} className="border-t hover:bg-gray-50">
                <td className="px-4 py-3">{t.nip}</td>
                <td className="px-4 py-3 font-medium">{t.nama}</td>
                <td className="px-4 py-3">{t.jabatan}</td>
                <td className="px-4 py-3">{t.gol}</td>
                <td className="px-4 py-3"><span className="px-2 py-1 bg-blue-100 text-blue-700 rounded text-xs">{t.status}</span></td>
                <td className="px-4 py-3">{t.jenisKelamin}</td>
                <td className="px-4 py-3">{t.agama}</td>
                <td className="px-4 py-3">{t.mataPelajaran}</td>
                {isAdmin && (
                  <td className="px-4 py-3">
                    <button onClick={() => { setEditingItem(t); setFormData(t); setShowAddForm(true); }} className="text-blue-600 hover:underline mr-2">Edit</button>
                    <button onClick={() => handleDelete("teacher", t.id)} className="text-red-600 hover:underline">Hapus</button>
                  </td>
                )}
              </tr>
            ))}
          </tbody>
        </table>
      </div>
    </div>
  );

  const renderEmployees = () => (
    <div className="space-y-4">
      <div className="flex justify-between items-center">
        <h2 className="text-2xl font-bold">Data Karyawan</h2>
        {isAdmin && (
          <div className="flex gap-2">
            <button 
              onClick={() => {
                const template = [
                  { nama: "Contoh Karyawan", nip: "123456789012345678", jabatan: "Tata Usaha", gol: "III/a", status: "PNS", jenisKelamin: "Laki-laki", agama: "Islam", statusAktif: true }
                ];
                downloadExcelTemplate(template, "template_karyawan.xlsx");
              }}
              className="px-3 py-2 bg-gray-600 text-white rounded-lg hover:bg-gray-700"
            >
              📄 Template
            </button>
            <label 
              onClick={() => { setImportType("employee"); setShowImportModal(true); }}
              className="px-4 py-2 bg-green-600 text-white rounded-lg hover:bg-green-700 cursor-pointer"
            >
              📥 Import
            </label>
            <button onClick={() => { setShowAddForm(true); setFormData({ nama: "", nip: "", jabatan: "", gol: "", status: "PNS", jenisKelamin: "Laki-laki", agama: "Islam", statusAktif: true }); }} className="px-4 py-2 bg-blue-600 text-white rounded-lg hover:bg-blue-700">
              + Tambah Karyawan
            </button>
          </div>
        )}
      </div>
      {showAddForm && renderForm("employee")}
      <div className="overflow-x-auto bg-white rounded-lg shadow">
        <table className="w-full text-sm">
          <thead className="bg-gray-100">
            <tr>
              <th className="px-4 py-3 text-left">NIP</th>
              <th className="px-4 py-3 text-left">Nama</th>
              <th className="px-4 py-3 text-left">Jabatan</th>
              <th className="px-4 py-3 text-left">Gol</th>
              <th className="px-4 py-3 text-left">Status</th>
              <th className="px-4 py-3 text-left">JK</th>
              <th className="px-4 py-3 text-left">Agama</th>
              <th className="px-4 py-3 text-left">Status</th>
              {isAdmin && <th className="px-4 py-3">Aksi</th>}
            </tr>
          </thead>
          <tbody>
            {employees.map((e) => (
              <tr key={e.id} className="border-t hover:bg-gray-50">
                <td className="px-4 py-3">{e.nip}</td>
                <td className="px-4 py-3 font-medium">{e.nama}</td>
                <td className="px-4 py-3">{e.jabatan}</td>
                <td className="px-4 py-3">{e.gol}</td>
                <td className="px-4 py-3"><span className="px-2 py-1 bg-green-100 text-green-700 rounded text-xs">{e.status}</span></td>
                <td className="px-4 py-3">{e.jenisKelamin}</td>
                <td className="px-4 py-3">{e.agama}</td>
                <td className="px-4 py-3"><span className={`px-2 py-1 rounded text-xs ${e.statusAktif ? "bg-green-100 text-green-700" : "bg-red-100 text-red-700"}`}>{e.statusAktif ? "Aktif" : "Tidak Aktif"}</span></td>
                {isAdmin && (
                  <td className="px-4 py-3">
                    <button onClick={() => { setEditingItem(e); setFormData(e); setShowAddForm(true); }} className="text-blue-600 hover:underline mr-2">Edit</button>
                    <button onClick={() => handleDelete("employee", e.id)} className="text-red-600 hover:underline">Hapus</button>
                  </td>
                )}
              </tr>
            ))}
          </tbody>
        </table>
      </div>
    </div>
  );

  const renderStudents = () => (
    <div className="space-y-4">
      <div className="flex justify-between items-center">
        <h2 className="text-2xl font-bold">Data Siswa</h2>
        {isAdmin && (
          <div className="flex gap-2">
            <button 
              onClick={() => {
                const template = [
                  { nis: "12345", namaSiswa: "Contoh Siswa", kelas: "X IPA 1" }
                ];
                downloadExcelTemplate(template, "template_siswa.xlsx");
              }}
              className="px-3 py-2 bg-gray-600 text-white rounded-lg hover:bg-gray-700"
            >
              📄 Template
            </button>
            <label 
              onClick={() => { setImportType("student"); setShowImportModal(true); }}
              className="px-4 py-2 bg-green-600 text-white rounded-lg hover:bg-green-700 cursor-pointer"
            >
              📥 Import
            </label>
            <button onClick={() => { setShowAddForm(true); setFormData({ nis: "", namaSiswa: "", kelas: "" }); }} className="px-4 py-2 bg-blue-600 text-white rounded-lg hover:bg-blue-700">
              + Tambah Siswa
            </button>
          </div>
        )}
      </div>
      {showAddForm && renderForm("student")}
      <div className="overflow-x-auto bg-white rounded-lg shadow">
        <table className="w-full text-sm">
          <thead className="bg-gray-100">
            <tr>
              <th className="px-4 py-3 text-left">NIS</th>
              <th className="px-4 py-3 text-left">Nama Siswa</th>
              <th className="px-4 py-3 text-left">Kelas</th>
              {isAdmin && <th className="px-4 py-3">Aksi</th>}
            </tr>
          </thead>
          <tbody>
            {students.map((s) => (
              <tr key={s.id} className="border-t hover:bg-gray-50">
                <td className="px-4 py-3">{s.nis}</td>
                <td className="px-4 py-3 font-medium">{s.namaSiswa}</td>
                <td className="px-4 py-3">{s.kelas}</td>
                {isAdmin && (
                  <td className="px-4 py-3">
                    <button onClick={() => { setEditingItem(s); setFormData(s); setShowAddForm(true); }} className="text-blue-600 hover:underline mr-2">Edit</button>
                    <button onClick={() => handleDelete("student", s.id)} className="text-red-600 hover:underline">Hapus</button>
                  </td>
                )}
              </tr>
            ))}
          </tbody>
        </table>
      </div>
    </div>
  );

  const renderClasses = () => (
    <div className="space-y-4">
      <div className="flex justify-between items-center">
        <h2 className="text-2xl font-bold">Data Kelas</h2>
        {isAdmin && (
          <div className="flex gap-2">
            <button 
              onClick={() => {
                const template = [
                  { kelas: "X IPA 1", Jurusan: "IPA", kapasitas: 32, waliKelas: "" }
                ];
                downloadExcelTemplate(template, "template_kelas.xlsx");
              }}
              className="px-3 py-2 bg-gray-600 text-white rounded-lg hover:bg-gray-700"
            >
              📄 Template
            </button>
            <label 
              onClick={() => { setImportType("class"); setShowImportModal(true); }}
              className="px-4 py-2 bg-green-600 text-white rounded-lg hover:bg-green-700 cursor-pointer"
            >
              📥 Import
            </label>
            <button onClick={() => { setShowAddForm(true); setFormData({ kelas: "", Jurusan: "IPA", kapasitas: 32, waliKelas: "" }); }} className="px-4 py-2 bg-blue-600 text-white rounded-lg hover:bg-blue-700">
              + Tambah Kelas
            </button>
          </div>
        )}
      </div>
      {showAddForm && renderForm("class")}
      <div className="overflow-x-auto bg-white rounded-lg shadow">
        <table className="w-full text-sm">
          <thead className="bg-gray-100">
            <tr>
              <th className="px-4 py-3 text-left">Kelas</th>
              <th className="px-4 py-3 text-left">Jurusan</th>
              <th className="px-4 py-3 text-left">Kapasitas</th>
              <th className="px-4 py-3 text-left">Wali Kelas</th>
              {isAdmin && <th className="px-4 py-3">Aksi</th>}
            </tr>
          </thead>
          <tbody>
            {classes.map((c) => (
              <tr key={c.id} className="border-t hover:bg-gray-50">
                <td className="px-4 py-3 font-medium">{c.kelas}</td>
                <td className="px-4 py-3"><span className="px-2 py-1 bg-purple-100 text-purple-700 rounded text-xs">{c.Jurusan}</span></td>
                <td className="px-4 py-3">{c.kapasitas}</td>
                <td className="px-4 py-3">{c.waliKelas || "-"}</td>
                {isAdmin && (
                  <td className="px-4 py-3">
                    <button onClick={() => { setEditingItem(c); setFormData(c); setShowAddForm(true); }} className="text-blue-600 hover:underline mr-2">Edit</button>
                    <button onClick={() => handleDelete("class", c.id)} className="text-red-600 hover:underline">Hapus</button>
                  </td>
                )}
              </tr>
            ))}
          </tbody>
        </table>
      </div>
    </div>
  );

  const renderAttendance = () => (
    <div className="space-y-4">
      <div className="flex justify-between items-center">
        <h2 className="text-2xl font-bold">Absensi Siswa</h2>
        {isAdmin && (
          <button onClick={() => { setShowAddForm(true); setFormData({ namaSiswa: "", kelas: "", tanggal: new Date().toISOString().split("T")[0], keterangan: "Hadir" }); }} className="px-4 py-2 bg-blue-600 text-white rounded-lg hover:bg-blue-700">
            + Tambah Absensi
          </button>
        )}
      </div>
      {showAddForm && renderForm("attendance")}
      <div className="overflow-x-auto bg-white rounded-lg shadow">
        <table className="w-full text-sm">
          <thead className="bg-gray-100">
            <tr>
              <th className="px-4 py-3 text-left">Nama Siswa</th>
              <th className="px-4 py-3 text-left">Kelas</th>
              <th className="px-4 py-3 text-left">Tanggal</th>
              <th className="px-4 py-3 text-left">Keterangan</th>
              {isAdmin && <th className="px-4 py-3">Aksi</th>}
            </tr>
          </thead>
          <tbody>
            {attendances.map((a) => (
              <tr key={a.id} className="border-t hover:bg-gray-50">
                <td className="px-4 py-3 font-medium">{a.namaSiswa}</td>
                <td className="px-4 py-3">{a.kelas}</td>
                <td className="px-4 py-3">{a.tanggal}</td>
                <td className="px-4 py-3">
                  <span className={`px-2 py-1 rounded text-xs ${
                    a.keterangan === "Hadir" ? "bg-green-100 text-green-700" :
                    a.keterangan === "Ijin" ? "bg-yellow-100 text-yellow-700" :
                    a.keterangan === "Sakit" ? "bg-orange-100 text-orange-700" :
                    "bg-red-100 text-red-700"
                  }`}>{a.keterangan}</span>
                </td>
                {isAdmin && (
                  <td className="px-4 py-3">
                    <button onClick={() => { setEditingItem(a); setFormData(a); setShowAddForm(true); }} className="text-blue-600 hover:underline mr-2">Edit</button>
                    <button onClick={() => handleDelete("attendance", a.id)} className="text-red-600 hover:underline">Hapus</button>
                  </td>
                )}
              </tr>
            ))}
          </tbody>
        </table>
      </div>
    </div>
  );

  const renderAchievements = () => (
    <div className="space-y-4">
      <div className="flex justify-between items-center">
        <h2 className="text-2xl font-bold">Prestasi Siswa</h2>
        {isAdmin && (
          <button onClick={() => { setShowAddForm(true); setFormData({ namaSiswa: "", kelas: "", jenisPrestasi: "", tingkat: "Sekolah", namaPrestasi: "", tahun: "" }); }} className="px-4 py-2 bg-blue-600 text-white rounded-lg hover:bg-blue-700">
            + Tambah Prestasi
          </button>
        )}
      </div>
      {showAddForm && renderForm("achievement")}
      <div className="grid grid-cols-1 md:grid-cols-2 lg:grid-cols-3 gap-4">
        {achievements.map((ach) => (
          <div key={ach.id} className="bg-white p-4 rounded-lg shadow hover:shadow-lg transition-shadow">
            <div className="flex items-start justify-between">
              <div>
                <h3 className="font-semibold text-lg">{ach.namaPrestasi}</h3>
                <p className="text-gray-600">{ach.namaSiswa}</p>
                <p className="text-sm text-gray-500">{ach.kelas}</p>
              </div>
              <span className="px-2 py-1 bg-yellow-100 text-yellow-700 rounded text-xs">{ach.tingkat}</span>
            </div>
            <div className="mt-3 flex gap-2 text-sm">
              <span className="text-gray-500">{ach.jenisPrestasi}</span>
              <span className="text-gray-300">|</span>
              <span className="text-gray-500">{ach.tahun}</span>
            </div>
            {isAdmin && (
              <div className="mt-3 pt-3 border-t flex gap-2">
                <button onClick={() => { setEditingItem(ach); setFormData(ach); setShowAddForm(true); }} className="text-blue-600 hover:underline text-sm">Edit</button>
                <button onClick={() => handleDelete("achievement", ach.id)} className="text-red-600 hover:underline text-sm">Hapus</button>
              </div>
            )}
          </div>
        ))}
      </div>
    </div>
  );

  const renderAgenda = () => (
    <div className="space-y-4">
      <div className="flex justify-between items-center">
        <h2 className="text-2xl font-bold">Agenda Sekolah</h2>
        {isAdmin && (
          <button onClick={() => { setShowAddForm(true); setFormData({ namaAgenda: "", tanggal: "", waktu: "", tempat: "", deskripsi: "", penanggungJawab: "" }); }} className="px-4 py-2 bg-blue-600 text-white rounded-lg hover:bg-blue-700">
            + Tambah Agenda
          </button>
        )}
      </div>
      {showAddForm && renderForm("agenda")}
      <div className="space-y-4">
        {agendas.map((ag) => (
          <div key={ag.id} className="bg-white p-4 rounded-lg shadow hover:shadow-lg transition-shadow">
            <div className="flex flex-col md:flex-row md:items-center justify-between gap-2">
              <div className="flex-1">
                <h3 className="font-semibold text-lg">{ag.namaAgenda}</h3>
                <p className="text-gray-600">{ag.deskripsi}</p>
              </div>
              <div className="text-sm text-gray-500 space-y-1">
                <p>📅 {ag.tanggal}</p>
                <p>🕐 {ag.waktu}</p>
                <p>📍 {ag.tempat}</p>
                <p>👤 {ag.penanggungJawab}</p>
              </div>
            </div>
            {isAdmin && (
              <div className="mt-3 pt-3 border-t flex gap-2">
                <button onClick={() => { setEditingItem(ag); setFormData(ag); setShowAddForm(true); }} className="text-blue-600 hover:underline text-sm">Edit</button>
                <button onClick={() => handleDelete("agenda", ag.id)} className="text-red-600 hover:underline text-sm">Hapus</button>
              </div>
            )}
          </div>
        ))}
      </div>
    </div>
  );

  const renderBackup = () => (
    <div className="space-y-6">
      <h2 className="text-2xl font-bold">Backup & Restore Data</h2>
      
      <div className="grid grid-cols-1 md:grid-cols-2 gap-6">
        <div className="bg-white p-6 rounded-lg shadow">
          <h3 className="text-lg font-semibold mb-4">Backup Data</h3>
          <p className="text-gray-600 mb-4">Simpan semua data aplikasi ke file JSON untuk menjaga keamanan data.</p>
          <button onClick={handleBackup} className="w-full px-4 py-3 bg-green-600 text-white rounded-lg hover:bg-green-700 flex items-center justify-center gap-2">
            <svg className="w-5 h-5" fill="none" stroke="currentColor" viewBox="0 0 24 24">
              <path strokeLinecap="round" strokeLinejoin="round" strokeWidth={2} d="M4 16v1a3 3 0 003 3h10a3 3 0 003-3v-1m-4-4l-4 4m0 0l-4-4m4 4V4" />
            </svg>
            Download Backup
          </button>
        </div>

        <div className="bg-white p-6 rounded-lg shadow">
          <h3 className="text-lg font-semibold mb-4">Restore Data</h3>
          <p className="text-gray-600 mb-4">Pulihkan data dari file backup JSON sebelumnya.</p>
          <label className="w-full px-4 py-3 bg-blue-600 text-white rounded-lg hover:bg-blue-700 flex items-center justify-center gap-2 cursor-pointer">
            <svg className="w-5 h-5" fill="none" stroke="currentColor" viewBox="0 0 24 24">
              <path strokeLinecap="round" strokeLinejoin="round" strokeWidth={2} d="M4 16v1a3 3 0 003 3h10a3 3 0 003-3v-1m-4-8l-4-4m0 0L8 8m4-4v12" />
            </svg>
            Pilih File Backup
            <input type="file" accept=".json" onChange={handleRestore} className="hidden" />
          </label>
        </div>
      </div>

      {/* Import Templates Section */}
      <div className="bg-white p-6 rounded-lg shadow">
        <h3 className="text-lg font-semibold mb-4">Template Import Data</h3>
        <p className="text-gray-600 mb-4">Unduh template dan import data guru, karyawan, siswa, atau kelas dari file JSON.</p>
        
        <div className="grid grid-cols-2 md:grid-cols-4 gap-4">
          <div className="border rounded-lg p-4 text-center">
            <div className="text-2xl mb-2">👨‍🏫</div>
            <h4 className="font-medium mb-2">Data Guru</h4>
            <div className="space-y-2">
              <button 
                onClick={() => {
                  const template = [
                    { nip: "123456789012345678", nama: "Contoh Guru", jabatan: "Guru", gol: "III/d", status: "ASN", jenisKelamin: "Laki-laki", agama: "Islam", mataPelajaran: "Matematika" }
                  ];
                  downloadExcelTemplate(template, "template_guru.xlsx");
                }}
                className="w-full px-3 py-2 bg-gray-100 text-gray-700 rounded-lg hover:bg-gray-200 text-sm"
              >
                Download Template
              </button>
              <label className="w-full px-3 py-2 bg-blue-600 text-white rounded-lg hover:bg-blue-700 text-sm cursor-pointer block">
                Import Data
                <input type="file" accept=".json,.xlsx,.xls" onChange={(e) => handleImport(e, "teacher")} className="hidden" />
              </label>
            </div>
          </div>

          <div className="border rounded-lg p-4 text-center">
            <div className="text-2xl mb-2">👥</div>
            <h4 className="font-medium mb-2">Data Karyawan</h4>
            <div className="space-y-2">
              <button 
                onClick={() => {
                  const template = [
                    { nama: "Contoh Karyawan", nip: "123456789012345678", jabatan: "Tata Usaha", gol: "III/a", status: "PNS", jenisKelamin: "Laki-laki", agama: "Islam", statusAktif: true }
                  ];
                  downloadExcelTemplate(template, "template_karyawan.xlsx");
                }}
                className="w-full px-3 py-2 bg-gray-100 text-gray-700 rounded-lg hover:bg-gray-200 text-sm"
              >
                Download Template
              </button>
              <label className="w-full px-3 py-2 bg-blue-600 text-white rounded-lg hover:bg-blue-700 text-sm cursor-pointer block">
                Import Data
                <input type="file" accept=".json,.xlsx,.xls" onChange={(e) => handleImport(e, "employee")} className="hidden" />
              </label>
            </div>
          </div>

          <div className="border rounded-lg p-4 text-center">
            <div className="text-2xl mb-2">🎓</div>
            <h4 className="font-medium mb-2">Data Siswa</h4>
            <div className="space-y-2">
              <button 
                onClick={() => {
                  const template = [
                    { nis: "12345", namaSiswa: "Contoh Siswa", kelas: "X IPA 1" }
                  ];
                  downloadExcelTemplate(template, "template_siswa.xlsx");
                }}
                className="w-full px-3 py-2 bg-gray-100 text-gray-700 rounded-lg hover:bg-gray-200 text-sm"
              >
                Download Template
              </button>
              <label className="w-full px-3 py-2 bg-blue-600 text-white rounded-lg hover:bg-blue-700 text-sm cursor-pointer block">
                Import Data
                <input type="file" accept=".json,.xlsx,.xls" onChange={(e) => handleImport(e, "student")} className="hidden" />
              </label>
            </div>
          </div>

          <div className="border rounded-lg p-4 text-center">
            <div className="text-2xl mb-2">🏫</div>
            <h4 className="font-medium mb-2">Data Kelas</h4>
            <div className="space-y-2">
              <button 
                onClick={() => {
                  const template = [
                    { kelas: "X IPA 1", Jurusan: "IPA", kapasitas: 32, waliKelas: "" }
                  ];
                  downloadExcelTemplate(template, "template_kelas.xlsx");
                }}
                className="w-full px-3 py-2 bg-gray-100 text-gray-700 rounded-lg hover:bg-gray-200 text-sm"
              >
                Download Template
              </button>
              <label className="w-full px-3 py-2 bg-blue-600 text-white rounded-lg hover:bg-blue-700 text-sm cursor-pointer block">
                Import Data
                <input type="file" accept=".json,.xlsx,.xls" onChange={(e) => handleImport(e, "class")} className="hidden" />
              </label>
            </div>
          </div>
        </div>
      </div>

      <div className="bg-yellow-50 p-4 rounded-lg border border-yellow-200">
        <h4 className="font-semibold text-yellow-800">ℹ️ Informasi Backup</h4>
        <ul className="text-sm text-yellow-700 mt-2 list-disc list-inside">
          <li>File backup包含 semua data: guru, karyawan, siswa, kelas, absensi, prestasi, dan agenda</li>
          <li>Simpan file backup di tempat yang aman</li>
          <li>Restore akan menimpa semua data yang ada</li>
        </ul>
      </div>
    </div>
  );

  const navItems = [
    { id: "dashboard", label: "Dashboard", icon: "🏠" },
    { id: "teachers", label: "Data Guru", icon: "👨‍🏫" },
    { id: "employees", label: "Data Karyawan", icon: "👥" },
    { id: "students", label: "Data Siswa", icon: "🎓" },
    { id: "classes", label: "Data Kelas", icon: "🏫" },
    { id: "attendance", label: "Absensi", icon: "📋" },
    { id: "achievements", label: "Prestasi", icon: "🏆" },
    { id: "agenda", label: "Agenda", icon: "📅" },
    { id: "backup", label: "Backup", icon: "💾" },
  ];

  return (
    <div className="min-h-screen bg-gray-100">
      {/* Header */}
      <header className="bg-gradient-to-r from-blue-700 to-blue-900 text-white shadow-lg">
        <div className="container mx-auto px-4 py-4">
          <div className="flex flex-col md:flex-row md:items-center justify-between gap-4">
            <div>
              <h1 className="text-xl md:text-2xl font-bold">SMA Negeri 6 Surakarta</h1>
              <p className="text-blue-200 text-sm">Sistem Manajemen Sekolah</p>
            </div>
            <div className="flex items-center gap-3">
              {isLoggedIn ? (
                <div className="flex items-center gap-3">
                  <span className="text-sm bg-green-500 px-3 py-1 rounded-full">Admin</span>
                  <button onClick={handleLogout} className="px-4 py-2 bg-red-500 hover:bg-red-600 rounded-lg text-sm">
                    Logout
                  </button>
                </div>
              ) : (
                <button onClick={() => setShowLoginModal(true)} className="px-4 py-2 bg-white text-blue-700 hover:bg-blue-50 rounded-lg text-sm font-medium">
                  Login Admin
                </button>
              )}
            </div>
          </div>
        </div>
      </header>

      {/* Login Modal */}
      {showLoginModal && (
        <div className="fixed inset-0 bg-black/50 flex items-center justify-center z-50 p-4">
          <div className="bg-white rounded-xl shadow-2xl w-full max-w-md p-6">
            <div className="flex justify-between items-center mb-4">
              <h2 className="text-xl font-bold">Login Admin</h2>
              <button onClick={() => setShowLoginModal(false)} className="text-gray-500 hover:text-gray-700">✕</button>
            </div>
            <form onSubmit={handleLogin} className="space-y-4">
              {loginError && <div className="p-3 bg-red-100 text-red-700 rounded-lg text-sm">{loginError}</div>}
              <div>
                <label className="block text-sm font-medium text-gray-700 mb-1">Username</label>
                <input type="text" value={loginForm.username} onChange={(e) => setLoginForm({ ...loginForm, username: e.target.value })} className="w-full px-4 py-2 border border-gray-300 rounded-lg focus:ring-2 focus:ring-blue-500 focus:border-transparent" placeholder="admin" />
              </div>
              <div>
                <label className="block text-sm font-medium text-gray-700 mb-1">Password</label>
                <input type="password" value={loginForm.password} onChange={(e) => setLoginForm({ ...loginForm, password: e.target.value })} className="w-full px-4 py-2 border border-gray-300 rounded-lg focus:ring-2 focus:ring-blue-500 focus:border-transparent" placeholder="admin123" />
              </div>
              <button type="submit" className="w-full py-2 bg-blue-600 text-white rounded-lg hover:bg-blue-700 font-medium">
                Login
              </button>
            </form>
          </div>
        </div>
      )}

      {/* Import Modal */}
      {showImportModal && (
        <div className="fixed inset-0 bg-black/50 flex items-center justify-center z-50 p-4">
          <div className="bg-white rounded-xl shadow-2xl w-full max-w-md p-6">
            <div className="flex justify-between items-center mb-4">
              <h2 className="text-xl font-bold">Import Data {importType === "teacher" ? "Guru" : importType === "employee" ? "Karyawan" : importType === "student" ? "Siswa" : "Kelas"}</h2>
              <button onClick={() => setShowImportModal(false)} className="text-gray-500 hover:text-gray-700">✕</button>
            </div>
            <div className="space-y-4">
              <div className="p-4 bg-blue-50 rounded-lg">
                <h3 className="font-medium text-blue-800 mb-2">Cara Import:</h3>
                <ol className="text-sm text-blue-700 list-decimal list-inside space-y-1">
                  <li>Unduh template di menu Backup</li>
                  <li>Isi data sesuai format template</li>
                  <li>Upload file JSON yang sudah diisi</li>
                </ol>
              </div>
              <div>
                <label className="block text-sm font-medium text-gray-700 mb-2">Pilih File JSON</label>
                <input 
                  type="file" 
                  accept=".json,.xlsx,.xls" 
                  onChange={(e) => handleImport(e, importType)} 
                  className="w-full px-4 py-2 border border-gray-300 rounded-lg focus:ring-2 focus:ring-blue-500 focus:border-transparent"
                />
              </div>
              <button onClick={() => setShowImportModal(false)} className="w-full py-2 bg-gray-300 text-gray-700 rounded-lg hover:bg-gray-400 font-medium">
                Tutup
              </button>
            </div>
          </div>
        </div>
      )}

      {/* Navigation */}
      <nav className="bg-white shadow-md sticky top-0 z-40">
        <div className="container mx-auto px-4">
          <div className="flex overflow-x-auto py-2 gap-1">
            {navItems.map((item) => (
              <button
                key={item.id}
                onClick={() => { setActiveTab(item.id as TabType); setShowAddForm(false); setEditingItem(null); }}
                className={`px-3 py-2 rounded-lg text-sm whitespace-nowrap transition-colors ${
                  activeTab === item.id
                    ? "bg-blue-600 text-white"
                    : "text-gray-600 hover:bg-gray-100"
                }`}
              >
                <span className="mr-1">{item.icon}</span>
                <span className="hidden sm:inline">{item.label}</span>
              </button>
            ))}
          </div>
        </div>
      </nav>

      {/* Main Content */}
      <main className="container mx-auto px-4 py-6">
        {!isLoggedIn && activeTab !== "dashboard" && (
          <div className="bg-yellow-50 border-l-4 border-yellow-500 p-4 mb-4">
            <p className="text-yellow-700">Mode Pengunjung - Anda hanya dapat melihat data. <button onClick={() => setShowLoginModal(true)} className="underline font-medium">Login</button> untuk mengelola data.</p>
          </div>
        )}
        
        {activeTab === "dashboard" && renderDashboard()}
        {activeTab === "teachers" && renderTeachers()}
        {activeTab === "employees" && renderEmployees()}
        {activeTab === "students" && renderStudents()}
        {activeTab === "classes" && renderClasses()}
        {activeTab === "attendance" && renderAttendance()}
        {activeTab === "achievements" && renderAchievements()}
        {activeTab === "agenda" && renderAgenda()}
        {activeTab === "backup" && renderBackup()}
      </main>

      {/* Footer */}
      <footer className="bg-gray-800 text-gray-400 py-6 mt-auto">
        <div className="container mx-auto px-4 text-center">
          <p>&copy; 2026 SMA Negeri 6 Surakarta. All rights reserved.</p>
          <p className="text-sm mt-2">Sistem Manajemen Sekolah v1.0</p>
        </div>
      </footer>
    </div>
  );
}
