(function () {
  'use strict';

  const now = new Date();
  let year = now.getFullYear();
  let monthIndex = now.getMonth();
  let customHolidays = {};

  function renderDays() {
    const daysCount = HolidaysTR.getDaysInMonth(year, monthIndex);
    const list = document.getElementById('dayList');
    const html = [];
    for (let d = 1; d <= daysCount; d++) {
      const wknd = HolidaysTR.getWeekendLabel(year, monthIndex, d);
      const hol = customHolidays[d] !== undefined ? customHolidays[d] : HolidaysTR.getOfficialHolidayName(year, monthIndex, d);
      const cls = hol ? 'is-holiday' : (wknd ? 'is-weekend' : '');
      const tag = [wknd, hol].filter(Boolean).join(' / ') || 'Normal İş Günü';
      html.push(`
        <div class="day-chip ${cls}" data-day="${d}" style="cursor:pointer;" title="Resmi tatil durumunu değiştirmek için tıklayın">
          <span>${HolidaysTR.formatDateTR(year, monthIndex, d, false)}</span>
          <span class="muted" style="color:inherit;">${tag}</span>
        </div>
      `);
    }
    list.innerHTML = html.join('');
  }

  document.addEventListener('DOMContentLoaded', () => {
    const selMonth = document.getElementById('selMonth');
    selMonth.innerHTML = HolidaysTR.MONTH_NAMES_TR
      .map((n, i) => `<option value="${i}" ${i === monthIndex ? 'selected' : ''}>${n}</option>`)
      .join('');
    document.getElementById('inpYear').value = String(year);

    selMonth.addEventListener('change', (e) => {
      monthIndex = Number(e.target.value);
      customHolidays = {};
      renderDays();
    });

    document.getElementById('inpYear').addEventListener('change', (e) => {
      year = Number(e.target.value) || now.getFullYear();
      customHolidays = {};
      renderDays();
    });

    document.getElementById('dayList').addEventListener('click', (e) => {
      const chip = e.target.closest('.day-chip');
      if (!chip) return;
      const d = Number(chip.dataset.day);
      const current = customHolidays[d] !== undefined ? customHolidays[d] : HolidaysTR.getOfficialHolidayName(year, monthIndex, d);
      customHolidays[d] = current ? '' : 'RESMİ TATİL';
      renderDays();
    });

    document.getElementById('btnDownload').addEventListener('click', async () => {
      try {
        await EmptyExcel.downloadEmptyExcel({
          year,
          monthIndex,
          customHolidays,
          adSoyad: document.getElementById('inpAdSoyad').value.trim(),
          personelNo: document.getElementById('inpPersonelNo').value.trim(),
          sicilNo: document.getElementById('inpSicilNo').value.trim()
        });
      } catch (err) {
        alert('Excel oluşturulamadı: ' + err.message);
      }
    });

    renderDays();
  });
})();
