(function () {
  var KEY = 'scms_sidebar_collapsed';
  var body = document.body;
  var btn = document.getElementById('sidebarToggle');

  function apply(collapsed) {
    body.classList.toggle('sidebar-collapsed', collapsed);
    if (btn) {
      btn.setAttribute('aria-expanded', collapsed ? 'false' : 'true');
      var icon = btn.querySelector('i');
      var text = btn.querySelector('.menu-text');
      if (icon) icon.className = collapsed ? 'bi bi-layout-sidebar-inset-reverse' : 'bi bi-layout-sidebar-inset';
      if (text) text.textContent = collapsed ? 'Expand' : 'Collapse';
      btn.title = collapsed ? 'Expand sidebar' : 'Collapse sidebar';
    }
  }

  var saved = null;
  try { saved = localStorage.getItem(KEY); } catch (e) {}
  if (saved === '1') apply(true);

  if (btn) {
    btn.addEventListener('click', function () {
      var collapsed = !body.classList.contains('sidebar-collapsed');
      apply(collapsed);
      try { localStorage.setItem(KEY, collapsed ? '1' : '0'); } catch (e) {}
    });
  }
})();
