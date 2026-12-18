/**
 * Modul laporan dan rekapitulasi kehadiran.
 * Periode dihitung dari catatan absensi yang tersimpan pada sheet ATTENDANCE.
 */

function getAttendanceReport(token, filters) {
  const auth = requireRole_(token, ['ADMIN', 'GURU']);
  const f = filters || {};
  const startDate = validateAttendanceDate_(f.startDate);
  const endDate = validateAttendanceDate_(f.endDate);
  if (startDate > endDate) throw new Error('Tanggal awal tidak boleh melewati tanggal akhir.');

  const spanDays = Math.floor((Date.parse(endDate + 'T00:00:00Z') - Date.parse(startDate + 'T00:00:00Z')) / 86400000) + 1;
  if (spanDays > 370) throw new Error('Rentang laporan maksimal 370 hari. Silakan pilih periode yang lebih pendek.');

  const allowed = teacherAllowedClasses_(auth);
  const kelas = String(f.kelas || '').trim();
  const query = String(f.q || '').trim().toLocaleLowerCase('id');

  if (kelas && allowed && !allowed.includes(kelas)) {
    throw new Error('Anda tidak memiliki akses untuk melihat laporan kelas ' + kelas + '.');
  }
  if (allowed && allowed.length === 0) {
    return {
      ok: true, startDate: startDate, endDate: endDate,
      summary: { HADIR: 0, SAKIT: 0, IZIN: 0, ALPA: 0, total: 0 },
      students: [], classes: []
    };
  }

  const studentMap = {};
  studentRows_().forEach(s => {
    if (s.status !== 'AKTIF') return;
    if (allowed && !allowed.includes(s.kelas)) return;
    if (kelas && s.kelas !== kelas) return;
    studentMap[s.student_id] = {
      student_id: s.student_id, nis_nisn: s.nis_nisn, nama: s.nama, kelas: s.kelas,
      HADIR: 0, SAKIT: 0, IZIN: 0, ALPA: 0, total: 0, percentage: 0
    };
  });

  const records = attendanceRows_().filter(a =>
    a.tanggal >= startDate && a.tanggal <= endDate &&
    (!allowed || allowed.includes(a.kelas)) &&
    (!kelas || a.kelas === kelas)
  );

  records.forEach(a => {
    if (!studentMap[a.student_id]) {
      studentMap[a.student_id] = {
        student_id: a.student_id, nis_nisn: a.nis_nisn, nama: a.nama, kelas: a.kelas,
        HADIR: 0, SAKIT: 0, IZIN: 0, ALPA: 0, total: 0, percentage: 0
      };
    }
    const row = studentMap[a.student_id];
    if (!Object.prototype.hasOwnProperty.call(row, a.status)) return;
    row[a.status]++;
    row.total++;
  });

  let students = Object.keys(studentMap).map(id => {
    const s = studentMap[id];
    s.percentage = s.total ? Math.round(s.HADIR / s.total * 100) : 0;
    return s;
  });

  if (query) {
    students = students.filter(s =>
      s.nama.toLocaleLowerCase('id').includes(query) ||
      s.nis_nisn.toLocaleLowerCase('id').includes(query)
    );
  }
  students.sort((a, b) => a.kelas.localeCompare(b.kelas, 'id') || a.nama.localeCompare(b.nama, 'id'));

  const summary = { HADIR: 0, SAKIT: 0, IZIN: 0, ALPA: 0, total: 0 };
  const classMap = {};
  students.forEach(s => {
    ['HADIR', 'SAKIT', 'IZIN', 'ALPA'].forEach(status => {
      summary[status] += s[status];
    });
    summary.total += s.total;
    if (!classMap[s.kelas]) classMap[s.kelas] = { kelas: s.kelas, HADIR: 0, SAKIT: 0, IZIN: 0, ALPA: 0, total: 0 };
    ['HADIR', 'SAKIT', 'IZIN', 'ALPA'].forEach(status => {
      classMap[s.kelas][status] += s[status];
    });
    classMap[s.kelas].total += s.total;
  });

  return {
    ok: true,
    startDate: startDate,
    endDate: endDate,
    summary: summary,
    students: students,
    classes: Object.keys(classMap).sort((a, b) => a.localeCompare(b, 'id')).map(k => classMap[k])
  };
}


/**
 * Mengambil riwayat absensi satu siswa pada rentang tanggal tertentu.
 * Hak akses kelas diperiksa di server agar guru tidak dapat membaca kelas lain.
 */
function getStudentAttendanceHistory(token, studentId, filters) {
  const auth = requireRole_(token, ['ADMIN', 'GURU']);
  const id = String(studentId || '').trim();
  if (!id) throw new Error('Identitas siswa tidak valid.');
  const student = studentRows_().find(s => s.student_id === id);
  if (!student) throw new Error('Data siswa tidak ditemukan.');
  const allowed = teacherAllowedClasses_(auth);
  if (allowed && !allowed.includes(student.kelas)) throw new Error('Anda tidak memiliki akses untuk melihat riwayat siswa ini.');
  const f = filters || {};
  const startDate = validateAttendanceDate_(f.startDate);
  const endDate = validateAttendanceDate_(f.endDate);
  if (startDate > endDate) throw new Error('Tanggal awal tidak boleh melewati tanggal akhir.');
  const spanDays = Math.floor((Date.parse(endDate + 'T00:00:00Z') - Date.parse(startDate + 'T00:00:00Z')) / 86400000) + 1;
  if (spanDays > 370) throw new Error('Rentang riwayat maksimal 370 hari.');
  const history = attendanceRows_().filter(a => a.student_id === id && a.tanggal >= startDate && a.tanggal <= endDate && (!allowed || allowed.includes(a.kelas))).sort((a,b) => b.tanggal.localeCompare(a.tanggal)).map(a => ({tanggal:a.tanggal, kelas:a.kelas, status:a.status, recorded_by:a.recorded_by}));
  const summary = {HADIR:0, SAKIT:0, IZIN:0, ALPA:0, total:history.length};
  history.forEach(a => { if (Object.prototype.hasOwnProperty.call(summary,a.status) && a.status !== 'total') summary[a.status]++; });
  return {ok:true, student:{student_id:student.student_id, nis_nisn:student.nis_nisn, nama:student.nama, kelas:student.kelas, jenis_kelamin:student.jenis_kelamin, status:student.status}, startDate:startDate, endDate:endDate, summary:summary, percentage:summary.total ? Math.round(summary.HADIR / summary.total * 100) : 0, history:history};
}
