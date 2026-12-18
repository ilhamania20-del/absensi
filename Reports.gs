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
