import test from 'node:test';
import assert from 'node:assert/strict';
import { execUrl, matchSheetStudent, normalizedName, sanitize, studentLevel } from '../appUtils.js';

test('sanitize membersihkan ruang dan aksara berbahaya', () => {
  assert.equal(sanitize('  <Ali> & "Abu"  '), 'Ali Abu');
});

test('execUrl menerima deployment /exec dan menukar /dev kepada /exec', () => {
  assert.equal(
    execUrl('https://script.google.com/macros/s/deployment/dev'),
    'https://script.google.com/macros/s/deployment/exec'
  );
  assert.equal(execUrl('javascript:alert(1)', ''), '');
});

test('normalizedName menyelaraskan jarak dan huruf besar', () => {
  assert.equal(normalizedName('  Ali   Bin   Abu  '), 'ali bin abu');
});

test('padanan nama dan kelas Sheet mengenal pasti murid yang betul', () => {
  const students = [
    { id: '1', nama: 'Ali Abu', kelas: '1 Anggerik' },
    { id: '2', nama: 'Ali Abu', kelas: '1 Cempaka' }
  ];
  assert.equal(matchSheetStudent(students, { nama: 'Ali Abu', kelas: '1 Cempaka' }).id, '2');
});

test('kelas kosong dalam Sheet tidak menukar murid kelas yang sama nama', () => {
  const students = [{ id: '1', nama: 'Ali Abu', kelas: '1 Anggerik' }];
  assert.equal(matchSheetStudent(students, { nama: 'Ali Abu', kelas: '' }).id, '1');
});

test('studentLevel mengenal pasti tingkatan daripada format kelas lazim', () => {
  assert.equal(studentLevel('Tingkatan 1 Anggerik'), 'Tingkatan 1');
  assert.equal(studentLevel('1 Anggerik'), 'Tingkatan 1');
  assert.equal(studentLevel('Form 4 Bestari'), 'Tingkatan 4');
  assert.equal(studentLevel('T5 Cemerlang'), 'Tingkatan 5');
});

import { calendarWeekday, attendanceSessions } from '../appUtils.js';

test('hari kalendar sebenar, tidak bergantung kepada zon waktu', () => {
  assert.equal(calendarWeekday('2026-12-24'), 'Khamis');
  assert.equal(calendarWeekday('2027-01-04'), 'Isnin');
  assert.equal(calendarWeekday('2026-02-30'), '');
});

test('tarikh baharu menggunakan hari tepat, sesi lama kekal boleh dicapai', () => {
  const old = {'2026-12-24|Isnin': {demo: {masa:'08:00'}}};
  assert.equal(attendanceSessions('2026-12-25', old, 'Isnin').selected, 'Jumaat');
  const result = attendanceSessions('2026-12-24', old);
  assert.equal(result.day, 'Khamis');
  assert.equal(result.selected, 'Isnin');
  assert.equal(result.legacy, true);
  assert.deepEqual(result.options, ['Khamis', 'Isnin']);
  assert.deepEqual(old, {'2026-12-24|Isnin': {demo: {masa:'08:00'}}});
});

test('rekod sesi kosong dan lebih daripada satu sesi tidak dipadam', () => {
  const records = {'2026-12-24|-': {a: {}}, '2026-12-24|Rabu': {b: {}}};
  assert.deepEqual(attendanceSessions('2026-12-24', records, 'Rabu').options, ['Khamis', '', 'Rabu']);
  assert.equal(attendanceSessions('2026-12-24', records, 'Rabu').selected, 'Rabu');
  assert.equal(attendanceSessions('2026-12-24', {...records, '2026-12-24|Khamis': {c: {}}}).selected, 'Khamis');
});
