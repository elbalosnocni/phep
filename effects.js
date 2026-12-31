(function () {
  // 1. Cấu hình khoảng thời gian kích hoạt (YYYY-MM-DD HH:mm)
  const WINDOWS = [
    { start: '2026-12-27 23:55', end: '2027-01-01 00:30' }, // Giao thừa Dương lịch
    { start: '2027-02-05 00:00', end: '2027-02-14 23:59' }  // Dịp Tết 2027 (tuỳ chỉnh theo lịch)
  ];

  // Thời lượng bắn mỗi lần mở trang (ms) & chỉ bắn 1 lần/phiên
  const DURATION_MS = 6000;
  const ONCE_PER_SESSION = true;

  function parseLocalDateTime(str) {
    const [datePart, timePart = '00:00'] = str.trim().split(' ');
    const [y, m, d] = datePart.split('-').map(Number);
    const [hh, mm] = timePart.split(':').map(Number);
    return new Date(y, m - 1, d, hh, mm, 0);
  }

  function isInActiveWindow(now = new Date()) {
    return WINDOWS.some(({ start, end }) => {
      const s = parseLocalDateTime(start);
      const e = parseLocalDateTime(end);
      return now >= s && now <= e;
    });
  }

  function launchFireworks() {
    if (ONCE_PER_SESSION && sessionStorage.getItem('fw_played') === '1') return;
    if (ONCE_PER_SESSION) sessionStorage.setItem('fw_played', '1');

    const canvas = document.createElement('canvas');
    canvas.style.cssText =
      'position:fixed;inset:0;width:100%;height:100%;pointer-events:none;z-index:9999;';
    document.body.appendChild(canvas);

    const ctx = canvas.getContext('2d');
    const resize = () => {
      canvas.width = window.innerWidth;
      canvas.height = window.innerHeight;
    };
    resize();
    window.addEventListener('resize', resize);

    const particles = [];
    const colors = ['#ff4d4f', '#ffd666', '#40a9ff', '#73d13d', '#ff85c0', '#ffffff'];

    function burst(x, y) {
      for (let i = 0; i < 36; i++) {
        const angle = (Math.PI * 2 * i) / 36 + (Math.random() - 0.5) * 0.2;
        const speed = 2 + Math.random() * 4.5;
        particles.push({
          x,
          y,
          vx: Math.cos(angle) * speed,
          vy: Math.sin(angle) * speed,
          alpha: 1,
          decay: 0.015 + Math.random() * 0.015,
          color: colors[Math.floor(Math.random() * colors.length)]
        });
      }
    }

    const startTime = performance.now();
    let lastBurst = 0;

    function frame(now) {
      const elapsed = now - startTime;
      ctx.clearRect(0, 0, canvas.width, canvas.height);

      if (elapsed < DURATION_MS && now - lastBurst > 450) {
        burst(
          canvas.width * (0.2 + Math.random() * 0.6),
          canvas.height * (0.18 + Math.random() * 0.35)
        );
        lastBurst = now;
      }

      for (let i = particles.length - 1; i >= 0; i--) {
        const p = particles[i];
        p.x += p.vx;
        p.y += p.vy;
        p.vy += 0.06; // trọng lực nhẹ
        p.alpha -= p.decay;

        if (p.alpha <= 0) {
          particles.splice(i, 1);
          continue;
        }

        ctx.globalAlpha = Math.max(0, p.alpha);
        ctx.fillStyle = p.color;
        ctx.beginPath();
        ctx.arc(p.x, p.y, 2.5, 0, Math.PI * 2);
        ctx.fill();
      }

      ctx.globalAlpha = 1;

      if (elapsed < DURATION_MS + 1200 || particles.length > 0) {
        requestAnimationFrame(frame);
      } else {
        window.removeEventListener('resize', resize);
        canvas.remove();
      }
    }

    requestAnimationFrame(frame);
  }

  window.addEventListener('DOMContentLoaded', () => {
    if (isInActiveWindow()) launchFireworks();
  });
})();
