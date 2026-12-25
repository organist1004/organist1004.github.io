/* organist.kr — Theme toggle & UI helpers */
(function () {
  function getTheme() {
    return document.documentElement.getAttribute('data-theme') || 'light';
  }
  function setTheme(next, persist) {
    document.documentElement.setAttribute('data-theme', next);
    if (persist) {
      try { localStorage.setItem('sulhee-theme', next); } catch (e) {}
    }
    var btn = document.getElementById('theme-toggle');
    if (btn) {
      var isDark = next === 'dark';
      btn.setAttribute('aria-pressed', String(isDark));
      var ko = document.documentElement.lang === 'ko';
      var label = isDark
        ? (ko ? '라이트 모드로 전환' : 'Switch to light mode')
        : (ko ? '다크 모드로 전환' : 'Switch to dark mode');
      btn.setAttribute('title', label);
      btn.setAttribute('aria-label', label);
    }
  }
  document.addEventListener('DOMContentLoaded', function () {
    setTheme(getTheme(), false);
    var btn = document.getElementById('theme-toggle');
    if (btn) {
      btn.addEventListener('click', function () {
        setTheme(getTheme() === 'dark' ? 'light' : 'dark', true);
      });
    }
  });
})();
