(function () {
  var popup = document.getElementById('relationship-popup');
  if (!popup) return;
  var pinned = null;
  var hideTimer = null;

  function namesFor(button) {
    var holder = button.parentElement ? button.parentElement.querySelector('.relationship-names') : null;
    if (!holder) return [];
    return Array.prototype.map.call(holder.querySelectorAll('span'), function (node) {
      return (node.textContent || '').trim();
    }).filter(Boolean);
  }

  function place(button) {
    var rect = button.getBoundingClientRect();
    popup.style.left = Math.round(rect.left) + 'px';
    popup.style.top = Math.round(rect.bottom + 6) + 'px';
  }

  function show(button) {
    var names = namesFor(button);
    popup.innerHTML = '';
    var title = document.createElement('strong');
    title.textContent = 'Related people';
    popup.appendChild(title);
    names.forEach(function (name) {
      var row = document.createElement('span');
      row.textContent = name;
      popup.appendChild(row);
    });
    place(button);
    popup.hidden = false;
    button.setAttribute('aria-expanded', 'true');
  }

  function hide() {
    if (pinned) pinned.setAttribute('aria-expanded', 'false');
    pinned = null;
    popup.hidden = true;
    document.querySelectorAll('.relationship-mark[aria-expanded="true"]').forEach(function (button) {
      button.setAttribute('aria-expanded', 'false');
    });
  }

  document.querySelectorAll('.relationship-mark').forEach(function (button) {
    button.addEventListener('mouseenter', function () {
      window.clearTimeout(hideTimer);
      if (!pinned) show(button);
    });
    button.addEventListener('mouseleave', function () {
      if (pinned === button) return;
      hideTimer = window.setTimeout(function () {
        if (!pinned && !popup.matches(':hover')) hide();
      }, 120);
    });
    button.addEventListener('click', function (event) {
      event.preventDefault();
      event.stopPropagation();
      if (pinned === button) {
        hide();
        return;
      }
      pinned = button;
      show(button);
    });
    button.addEventListener('focus', function () {
      if (!pinned) show(button);
    });
    button.addEventListener('blur', function () {
      if (!pinned) hide();
    });
  });

  popup.addEventListener('mouseenter', function () {
    window.clearTimeout(hideTimer);
  });
  popup.addEventListener('mouseleave', function () {
    if (!pinned) hide();
  });
  document.addEventListener('click', function (event) {
    if (!pinned) return;
    if (event.target === pinned || pinned.contains(event.target) || popup.contains(event.target)) return;
    hide();
  });
  window.addEventListener('scroll', function () {
    if (!popup.hidden && pinned) place(pinned);
  }, true);
})();
