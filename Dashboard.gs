/**
 * Data Dashboard Kehadiran.
 * Menyajikan ringkasan sesuai peran dan kelas yang boleh diakses.
 */
function getDashboardData(token, dateValue) {
  const auth = requireRole_(token, ['ADMIN', 'GURU']);
  const tanggal = validateAttendanceDate_(dateValue);
  const allowed = teacherAllowedClasses_(auth);
  let activeStudents = studentRows_().filter(s => s.status === 'AKTIF');
  if (allowed) activeStudents = activeStudents.filter(s => allowed.includes(s.kelas));

  let attendance = attendanceRows_().filter(a => a.tanggal === tanggal);
  if (allowed) attendance = attendance.filter(a => allowed.includes(a.kelas));

  const summary = { HADIR: 0, SAKIT: 0, IZIN: 0, ALPA: 0 };
  const classMap = {};
  activeStudents.forEach(s => {
    if (!classMap[s.kelas]) classMap[s.kelas] = {
      kelas: s.kelas, totalStudents: 0, HADIR: 0, SAKIT: 0, IZIN: 0, ALPA: 0, recorded: 0
    };
    classMap[s.kelas].totalStudents++;
  });

  attendance.forEach(a => {
    if (!Object.prototype.hasOwnProperty.call(summary, a.status)) return;
    summary[a.status]++;
    if (!classMap[a.kelas]) return;
    classMap[a.kelas][a.status]++;
    classMap[a.kelas].recorded++;
  });

  const classes = Object.keys(classMap).sort((a,b) => a.localeCompare(b, 'id')).map(name => {
    const c = classMap[name];
    c.percentage = c.totalStudents ? Math.round(c.HADIR / c.totalStudents * 100) : 0;
    return c;
  });
  const totalStudents = activeStudents.length;
  const percentage = totalStudents ? Math.round(summary.HADIR / totalStudents * 100) : 0;

  return {
    ok: true,
    tanggal: tanggal,
    totalStudents: totalStudents,
    summary: summary,
    percentage: percentage,
    classes: classes
  };
}
