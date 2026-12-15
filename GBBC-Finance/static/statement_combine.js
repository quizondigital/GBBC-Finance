(function () {
  var modal = document.getElementById('statement-modal');
  if (!modal) return;

  var search = document.getElementById('statement-people-search');
  var list = document.getElementById('statement-people');
  var namesBox = document.getElementById('statement-names');
  var nameChoices = document.getElementById('statement-name-choices');
  var rememberRow = document.getElementById('statement-remember-row');
  var remember = document.getElementById('statement-remember');
  var errorBox = document.getElementById('statement-error');
  var generate = document.getElementById('statement-generate');
  var cancel = document.getElementById('statement-cancel');
  var people = [];
  var checked = {};
  var currentId = null;
  var letterPersonId = null;
  var postUrl = '';
  var csrf = '';

  function csrfToken() {
    return modal.getAttribute('data-csrf') || csrf;
  }

  function selectedPeople() {
    return people.filter(function (person) { return checked[person.id]; });
  }

  function showError(message) {
    errorBox.hidden = !message;
    errorBox.textContent = message || '';
  }

  function renderNames() {
    var selected = selectedPeople();
    var multiple = selected.length > 1;
    namesBox.hidden = !multiple;
    rememberRow.hidden = !multiple;
    if (!multiple) {
      letterPersonId = selected.length ? selected[0].id : currentId;
      return;
    }
    if (!selected.some(function (person) { return person.id === letterPersonId; })) {
      letterPersonId = currentId;
      if (!selected.some(function (person) { return person.id === letterPersonId; })) {
        letterPersonId = selected[0].id;
      }
    }
    nameChoices.innerHTML = '';
    selected.forEach(function (person) {
      var label = document.createElement('label');
      label.className = 'checkbox-row';
      var input = document.createElement('input');
      input.type = 'radio';
      input.name = 'letter_person_id';
      input.value = String(person.id);
      input.checked = person.id === letterPersonId;
      input.addEventListener('change', function () {
        letterPersonId = person.id;
      });
      label.appendChild(input);
      label.appendChild(document.createTextNode(person.name));
      nameChoices.appendChild(label);
    });
  }

  function renderList() {
    var term = (search.value || '').trim().toLowerCase();
    list.innerHTML = '';
    people.forEach(function (person) {
      var haystack = (person.name + ' ' + (person.record_number || '')).toLowerCase();
      if (term && haystack.indexOf(term) === -1 && !checked[person.id]) return;
      var label = document.createElement('label');
      label.className = 'checkbox-row';
      var input = document.createElement('input');
      input.type = 'checkbox';
      input.value = String(person.id);
      input.checked = !!checked[person.id];
      input.disabled = person.id === currentId;
      input.addEventListener('change', function () {
        checked[person.id] = input.checked;
        if (person.id === currentId) checked[person.id] = true;
        renderNames();
      });
      label.appendChild(input);
      label.appendChild(document.createTextNode(person.name + (person.record_number ? ' (' + person.record_number + ')' : '')));
      list.appendChild(label);
    });
    if (!list.children.length) {
      var empty = document.createElement('p');
      empty.className = 'empty';
      empty.textContent = 'No matching people.';
      list.appendChild(empty);
    }
  }

  function closeModal() {
    modal.hidden = true;
    showError('');
  }

  function openModal(link) {
    currentId = Number(link.getAttribute('data-person-id'));
    letterPersonId = currentId;
    postUrl = link.getAttribute('href');
    search.value = '';
    remember.checked = false;
    showError('');
    fetch(link.getAttribute('data-options-url'), {
      headers: { Accept: 'application/json' },
      credentials: 'same-origin',
    })
      .then(function (response) {
        if (!response.ok) throw new Error('Could not load people.');
        return response.json();
      })
      .then(function (data) {
        people = data.people || [];
        checked = {};
        (data.checked_ids || []).forEach(function (id) { checked[id] = true; });
        checked[currentId] = true;
        if ((data.checked_ids || []).length > 1) remember.checked = true;
        renderList();
        renderNames();
        modal.hidden = false;
        search.focus();
      })
      .catch(function () {
        window.alert('Could not load people for this letter.');
      });
  }

  document.querySelectorAll('a.statement-pdf').forEach(function (link) {
    link.addEventListener('click', function (event) {
      event.preventDefault();
      openModal(link);
    });
  });

  search.addEventListener('input', renderList);
  cancel.addEventListener('click', closeModal);
  modal.addEventListener('click', function (event) {
    if (event.target === modal) closeModal();
  });
  document.addEventListener('keydown', function (event) {
    if (event.key === 'Escape' && !modal.hidden) closeModal();
  });

  generate.addEventListener('click', function () {
    var selected = selectedPeople();
    if (!selected.length) {
      showError('Select at least one person.');
      return;
    }
    var body = new FormData();
    body.append('csrf_token', csrfToken());
    selected.forEach(function (person) {
      body.append('person_id', String(person.id));
    });
    body.append('letter_person_id', String(letterPersonId || currentId));
    if (remember.checked && selected.length > 1) body.append('remember_relationship', '1');
    generate.disabled = true;
    showError('');
    fetch(postUrl, { method: 'POST', body: body, credentials: 'same-origin' })
      .then(function (response) {
        if (!response.ok) {
          return response.text().then(function (text) {
            throw new Error(text || 'Could not generate the PDF.');
          });
        }
        var disposition = response.headers.get('Content-Disposition') || '';
        var match = disposition.match(/filename="?([^"]+)"?/);
        return response.blob().then(function (blob) {
          return { blob: blob, filename: match ? match[1] : 'GBBC_statement.pdf' };
        });
      })
      .then(function (file) {
        var url = URL.createObjectURL(file.blob);
        var download = document.createElement('a');
        download.href = url;
        download.download = file.filename;
        document.body.appendChild(download);
        download.click();
        download.remove();
        URL.revokeObjectURL(url);
        closeModal();
      })
      .catch(function (error) {
        showError(error.message || 'Could not generate the PDF.');
      })
      .then(function () {
        generate.disabled = false;
      });
  });

})();
