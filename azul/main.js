(function () {
  var pages = ['home', 'about', 'services', 'blog', 'contact'];
  function show() {
    var id = (location.hash || '#home').slice(1);
    if (pages.indexOf(id) < 0) id = 'home';
    pages.forEach(function (p) {
      document.getElementById(p).classList.toggle('active', p === id);
    });
    document.querySelectorAll('.nav ul a').forEach(function (a) {
      a.classList.toggle('current', a.dataset.page === id && !a.classList.contains('cta'));
      if (a.classList.contains('cta')) a.classList.toggle('current', a.dataset.page === id);
    });
    window.scrollTo(0, 0);
  }
  window.addEventListener('hashchange', show);
  document.getElementById('year').textContent = new Date().getFullYear();
  show();
})();
