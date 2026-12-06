'use strict';
(() => {
  const tokenInput = document.getElementById('token');
  const loginBtn = document.getElementById('loginBtn');
  const dashboard = document.getElementById('dashboard');
  const message = document.getElementById('message');
  const rows = document.getElementById('rows');
  const count = document.getElementById('count');
  let adminToken = '';

  function setMessage(text, error = true) {
    message.textContent = text;
    message.className = error ? 'error' : 'success';
  }
  async function authorizedFetch(url) {
    const response = await fetch(url, {
      headers: { Authorization: 'Bearer ' + adminToken },
      cache: 'no-store'
    });
    if (response.status === 401) throw new Error('رمز الإدارة غير صحيح.');
    if (!response.ok) throw new Error('تعذر إكمال الطلب. حاول مرة أخرى.');
    return response;
  }
  function cell(value) {
    const td = document.createElement('td');
    td.textContent = value || '—';
    return td;
  }
  async function loadRegistrations() {
    try {
      setMessage('جارٍ تحميل التسجيلات...', false);
      const response = await authorizedFetch('/api/admin/registrations');
      const data = await response.json();
      rows.replaceChildren();
      if (!data.length) {
        const tr = document.createElement('tr');
        const td = cell('لا توجد تسجيلات بعد.');
        td.colSpan = 9;
        tr.appendChild(td);
        rows.appendChild(tr);
      } else {
        data.forEach(record => {
          const tr = document.createElement('tr');
          [record.registrationId, record.createdAt, record.riderName, record.riderId,
           record.riderPhone, record.horseNameAr, record.horseNameEn,
           record.ownerName, record.ownerPhone].forEach(value => tr.appendChild(cell(value)));
          rows.appendChild(tr);
        });
      }
      count.textContent = 'عدد التسجيلات: ' + data.length;
      dashboard.hidden = false;
      setMessage('تم تحميل البيانات بنجاح.', false);
    } catch (error) {
      dashboard.hidden = true;
      setMessage(error.message);
      if (error.message.includes('رمز الإدارة')) adminToken = '';
    }
  }
  loginBtn.addEventListener('click', async () => {
    adminToken = tokenInput.value.trim();
    if (!adminToken) return setMessage('يرجى إدخال رمز الإدارة.');
    await loadRegistrations();
    if (dashboard.hidden) adminToken = '';
    else tokenInput.value = '';
  });
  document.getElementById('refreshBtn').addEventListener('click', loadRegistrations);
  document.getElementById('logoutBtn').addEventListener('click', () => {
    adminToken = '';
    tokenInput.value = '';
    dashboard.hidden = true;
    rows.replaceChildren();
    setMessage('تم تسجيل الخروج.', false);
  });
  document.getElementById('downloadBtn').addEventListener('click', async () => {
    try {
      const response = await authorizedFetch('/admin/registrations.xlsx');
      const blob = await response.blob();
      const url = URL.createObjectURL(blob);
      const a = document.createElement('a');
      a.href = url;
      a.download = 'sabeq-registrations.xlsx';
      document.body.appendChild(a);
      a.click();
      a.remove();
      URL.revokeObjectURL(url);
      setMessage('بدأ تنزيل ملف Excel.', false);
    } catch (error) { setMessage(error.message); }
  });
})();