// El reloj visual avanza desde la hora de Bolivia enviada por Python.
(function () {
  const clock = document.getElementById('live-clock');
  if (clock) {
    const parts = clock.textContent.trim().split(':').map(Number);
    let seconds = (parts[0] || 0) * 3600 + (parts[1] || 0) * 60 + (parts[2] || 0);
    window.setInterval(() => {
      seconds = (seconds + 1) % 86400;
      const h = Math.floor(seconds / 3600);
      const m = Math.floor((seconds % 3600) / 60);
      const s = seconds % 60;
      clock.textContent = [h, m, s].map((part) => String(part).padStart(2, '0')).join(':');
    }, 1000);
  }

  document.querySelectorAll('form[data-confirm]').forEach((form) => {
    form.addEventListener('submit', (event) => {
      if (!window.confirm(form.dataset.confirm)) event.preventDefault();
    });
  });
})();
