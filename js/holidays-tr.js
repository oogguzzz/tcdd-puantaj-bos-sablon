/**
 * Türkiye Resmi Tatilleri (Milli ve Dini Bayramlar) & Takvim Yardımcıları
 */
(function (root, factory) {
  if (typeof module === 'object' && module.exports) {
    module.exports = factory();
  } else {
    root.HolidaysTR = factory();
  }
})(typeof self !== 'undefined' ? self : this, function () {
  'use strict';

  const MONTH_NAMES_TR = [
    'Ocak', 'Şubat', 'Mart', 'Nisan', 'Mayıs', 'Haziran',
    'Temmuz', 'Ağustos', 'Eylül', 'Ekim', 'Kasım', 'Aralık'
  ];

  // Sabit Resmi Tatiller (Ay 0-tabanlı)
  const FIXED_HOLIDAYS = [
    { month: 0, day: 1, name: 'YILBAŞI' },
    { month: 3, day: 23, name: '23 NİSAN' },
    { month: 4, day: 1, name: '1 MAYIS' },
    { month: 4, day: 19, name: '19 MAYIS' },
    { month: 6, day: 15, name: '15 TEMMUZ' },
    { month: 7, day: 30, name: '30 AĞUSTOS' },
    { month: 9, day: 29, name: '29 EKİM' }
  ];

  // Dini Bayramlar (2025 - 2028) - YYYY-MM-DD (1-tabanlı ay)
  const RELIGIOUS_HOLIDAYS = {
    // 2025
    '2025-03-30': 'RAMAZAN BAY.',
    '2025-03-31': 'RAMAZAN BAY.',
    '2025-04-01': 'RAMAZAN BAY.',
    '2025-06-06': 'KURBAN BAY.',
    '2025-06-07': 'KURBAN BAY.',
    '2025-06-08': 'KURBAN BAY.',
    '2025-06-09': 'KURBAN BAY.',
    // 2026
    '2026-03-20': 'RAMAZAN BAY.',
    '2026-03-21': 'RAMAZAN BAY.',
    '2026-03-22': 'RAMAZAN BAY.',
    '2026-05-27': 'KURBAN BAY.',
    '2026-05-28': 'KURBAN BAY.',
    '2026-05-29': 'KURBAN BAY.',
    '2026-05-30': 'KURBAN BAY.',
    // 2027
    '2027-03-09': 'RAMAZAN BAY.',
    '2027-03-10': 'RAMAZAN BAY.',
    '2027-03-11': 'RAMAZAN BAY.',
    '2027-05-16': 'KURBAN BAY.',
    '2027-05-17': 'KURBAN BAY.',
    '2027-05-18': 'KURBAN BAY.',
    '2027-05-19': 'KURBAN BAY.',
    // 2028
    '2028-02-26': 'RAMAZAN BAY.',
    '2028-02-27': 'RAMAZAN BAY.',
    '2028-02-28': 'RAMAZAN BAY.',
    '2028-05-05': 'KURBAN BAY.',
    '2028-05-06': 'KURBAN BAY.',
    '2028-05-07': 'KURBAN BAY.',
    '2028-05-08': 'KURBAN BAY.'
  };

  function pad2(n) {
    return String(n).padStart(2, '0');
  }

  function getDaysInMonth(year, monthIndex) {
    return new Date(year, monthIndex + 1, 0).getDate();
  }

  function getDayOfWeek(year, monthIndex, day) {
    return new Date(year, monthIndex, day).getDay();
  }

  function getWeekendLabel(year, monthIndex, day) {
    const dow = getDayOfWeek(year, monthIndex, day);
    if (dow === 6) return 'CUMARTESİ';
    if (dow === 0) return 'PAZAR';
    return '';
  }

  function getOfficialHolidayName(year, monthIndex, day) {
    const fixed = FIXED_HOLIDAYS.find(h => h.month === monthIndex && h.day === day);
    if (fixed) return fixed.name;
    const key = `${year}-${pad2(monthIndex + 1)}-${pad2(day)}`;
    return RELIGIOUS_HOLIDAYS[key] || '';
  }

  function formatDateTR(year, monthIndex, day, shortYear) {
    const y = shortYear ? String(year).slice(-2) : String(year);
    return `${day}.${monthIndex + 1}.${y}`;
  }

  return {
    MONTH_NAMES_TR,
    getDaysInMonth,
    getDayOfWeek,
    getWeekendLabel,
    getOfficialHolidayName,
    formatDateTR
  };
});
