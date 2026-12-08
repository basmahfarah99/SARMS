function selectStatus(button, status) {
  const row = button.closest('.student-row');
  if (!row) return;
  row.querySelectorAll('.status').forEach(b => b.classList.remove('active'));
  button.classList.add('active');
  row.dataset.status = status;
}

function markAll(status) {
  document.querySelectorAll('.student-row').forEach(row => {
    const btn = row.querySelector('.status.' + status.toLowerCase());
    if (btn) selectStatus(btn, status);
  });
}

async function saveAttendance(date) {
  const list = document.getElementById('studentList');
  if (!list) return;
  const records = [];
  document.querySelectorAll('.student-row').forEach(row => {
    let status = row.dataset.status;
    if (!status) {
      if (row.querySelector('.status.present.active')) status = 'Present';
      else if (row.querySelector('.status.absent.active')) status = 'Absent';
      else if (row.querySelector('.status.late.active')) status = 'Late';
    }
    if (status) records.push({student_id: row.dataset.studentId, status});
  });
  if (!records.length) {
    alert('Please select attendance first.');
    return;
  }
  const mode = document.getElementById('attendanceMode')?.value || 'Manual';
  try {
    const response = await fetch(`/teacher/course/${list.dataset.courseId}/save`, {
      method: 'POST',
      headers: {'Content-Type': 'application/json'},
      body: JSON.stringify({records, date, mode})
    });
    const result = await response.json();
    if (!response.ok || !result.ok) throw new Error(result.message || 'Save failed');
    const toast = document.getElementById('successMessage');
    if (toast) {
      toast.innerHTML = `<strong>Attendance saved</strong><span>${result.message}</span>`;
      toast.classList.remove('hidden');
    }
    setTimeout(() => window.location.reload(), 1600);
  } catch (e) {
    alert(e.message || 'An error occurred while saving attendance.');
  }
}

document.addEventListener('DOMContentLoaded', () => {
  const search = document.getElementById('courseSearch');
  if (search) {
    search.addEventListener('input', () => {
      const q = search.value.toLowerCase();
      document.querySelectorAll('.course-card').forEach(card => {
        card.style.display = card.innerText.toLowerCase().includes(q) ? '' : 'none';
      });
    });
  }

  document.querySelectorAll('[data-progress]').forEach(el => {
    const value = Math.max(0, Math.min(100, parseFloat(el.dataset.progress) || 0));
    el.style.width = value + '%';
  });

  document.querySelectorAll('.bars').forEach(chart => {
    const total = Math.max(1, parseFloat(chart.dataset.total) || 1);
    chart.querySelectorAll('[data-value]').forEach(bar => {
      const value = Math.max(0, parseFloat(bar.dataset.value) || 0);
      bar.style.width = Math.min(100, (value / total) * 100) + '%';
    });
  });

  document.querySelectorAll('.donut').forEach(el => {
    const n = parseFloat(el.dataset.normal) || 0;
    const w = parseFloat(el.dataset.warning) || 0;
    const d = parseFloat(el.dataset.debarred) || 0;
    const total = Math.max(1, n + w + d);
    const np = n / total * 100;
    const wp = w / total * 100;
    el.style.background = `conic-gradient(#2da36f 0 ${np}%, #e0a338 ${np}% ${np + wp}%, #d95d6a ${np + wp}% 100%)`;
  });
});
