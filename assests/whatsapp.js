// Homelyo WhatsApp enquiry chat (+49 1512 4905750)
// One-file embed: asks a few questions, then opens WhatsApp with the answers.
(function () {
  if (document.getElementById('homelyo-whatsapp')) return;

  var PHONE = '4915124905750';
  var detectedRoom = (document.title.match(/KE[1-4]/i) || [''])[0].toUpperCase();
  var questions = [
    { key: 'name', label: 'Name', prompt: 'Hi! What is your name?', type: 'text', placeholder: 'Your name' },
    { key: 'room', label: 'Room', prompt: 'Which room are you interested in?', type: 'choice',
      options: ['KE1', 'KE2', 'KE3', 'KE4', 'Any available room'] },
    { key: 'moveIn', label: 'Move-in date', prompt: 'When would you like to move in?', type: 'date' },
    { key: 'duration', label: 'Duration', prompt: 'How long do you plan to stay?', type: 'choice',
      options: ['1–3 months', '3–6 months', '6–12 months', '12+ months', 'Flexible'] },
    { key: 'occupants', label: 'Occupants', prompt: 'How many people will stay in the room?', type: 'choice',
      options: ['1 person', '2 people', '3+ people'] }
  ];
  var answers = {};
  var step = 0;

  var style = document.createElement('style');
  style.textContent =
    '#homelyo-whatsapp{position:fixed;right:16px;bottom:16px;z-index:9999;background:#25D366;color:#fff;' +
    'font:600 15px system-ui,sans-serif;padding:12px 18px;border:0;border-radius:999px;cursor:pointer;' +
    'box-shadow:0 4px 16px rgba(0,0,0,.25)}' +
    '#homelyo-wa-panel{position:fixed;right:16px;bottom:72px;z-index:10000;width:min(340px,calc(100vw - 32px));' +
    'background:#fff;color:#17212b;border-radius:18px;box-shadow:0 12px 40px rgba(0,0,0,.28);overflow:hidden;' +
    'font:15px/1.45 system-ui,sans-serif;display:none}' +
    '#homelyo-wa-panel.open{display:block}' +
    '.hwa-head{background:#075E54;color:#fff;padding:14px 16px;display:flex;justify-content:space-between;align-items:center}' +
    '.hwa-head strong{font-size:16px}.hwa-close{background:none;border:0;color:#fff;font-size:22px;cursor:pointer;line-height:1}' +
    '.hwa-body{padding:16px;max-height:min(520px,calc(100vh - 150px));overflow:auto;background:#ece5dd}' +
    '.hwa-msg{background:#fff;border-radius:10px;padding:10px 12px;margin:0 0 10px;box-shadow:0 1px 1px rgba(0,0,0,.12)}' +
    '.hwa-msg.me{background:#dcf8c6;margin-left:48px}' +
    '.hwa-progress{font-size:12px;color:#5b6b73;margin:0 0 8px}' +
    '.hwa-input{width:100%;box-sizing:border-box;padding:11px 12px;border:1px solid #b8c4c9;border-radius:10px;font:inherit;background:#fff}' +
    '.hwa-options{display:flex;flex-wrap:wrap;gap:8px;margin-top:4px}' +
    '.hwa-option,.hwa-next,.hwa-back,.hwa-send{font:600 14px system-ui,sans-serif;border-radius:999px;cursor:pointer}' +
    '.hwa-option{background:#fff;color:#075E54;border:1px solid #25D366;padding:9px 13px}' +
    '.hwa-option:hover,.hwa-option:focus{background:#dcf8c6}' +
    '.hwa-actions{display:flex;justify-content:space-between;gap:10px;margin-top:14px}' +
    '.hwa-back{background:transparent;color:#075E54;border:0;padding:10px 4px}' +
    '.hwa-next,.hwa-send{background:#25D366;color:#fff;border:0;padding:11px 18px}' +
    '.hwa-send{width:100%;margin-top:12px}.hwa-error{color:#b3261e;font-size:13px;margin-top:8px;min-height:18px}' +
    '.hwa-note{font-size:12px;color:#5b6b73;margin-top:10px;text-align:center}';
  document.head.appendChild(style);

  var button = document.createElement('button');
  button.id = 'homelyo-whatsapp';
  button.type = 'button';
  button.textContent = 'WhatsApp enquiry';
  button.setAttribute('aria-label', 'Start a WhatsApp room enquiry');
  button.setAttribute('aria-expanded', 'false');

  var panel = document.createElement('section');
  panel.id = 'homelyo-wa-panel';
  panel.setAttribute('role', 'dialog');
  panel.setAttribute('aria-label', 'Homelyo WhatsApp enquiry');
  panel.innerHTML =
    '<div class="hwa-head"><strong>Homelyo room enquiry</strong>' +
    '<button class="hwa-close" type="button" aria-label="Close enquiry">&times;</button></div>' +
    '<div class="hwa-body"></div>';
  document.body.appendChild(panel);
  document.body.appendChild(button);

  var body = panel.querySelector('.hwa-body');
  panel.querySelector('.hwa-close').addEventListener('click', closePanel);
  button.addEventListener('click', function () {
    panel.classList.contains('open') ? closePanel() : openPanel();
  });

  function openPanel() {
    panel.classList.add('open');
    button.setAttribute('aria-expanded', 'true');
    render();
  }
  function closePanel() {
    panel.classList.remove('open');
    button.setAttribute('aria-expanded', 'false');
    button.focus();
  }
  function el(tag, className, text) {
    var node = document.createElement(tag);
    if (className) node.className = className;
    if (text != null) node.textContent = text;
    return node;
  }
  function addHistory() {
    for (var i = 0; i < step; i++) {
      body.appendChild(el('p', 'hwa-msg', questions[i].prompt));
      body.appendChild(el('p', 'hwa-msg me', answers[questions[i].key] || ''));
    }
  }
  function render() {
    body.textContent = '';
    if (step >= questions.length) return renderSummary();
    var q = questions[step];
    addHistory();
    body.appendChild(el('p', 'hwa-progress', 'Question ' + (step + 1) + ' of ' + questions.length));
    body.appendChild(el('p', 'hwa-msg', q.prompt));

    var error = el('div', 'hwa-error');
    error.setAttribute('role', 'alert');

    if (q.type === 'choice') {
      var options = el('div', 'hwa-options');
      q.options.forEach(function (option) {
        var choice = el('button', 'hwa-option', option);
        choice.type = 'button';
        choice.addEventListener('click', function () { answer(option); });
        options.appendChild(choice);
      });
      body.appendChild(options);
      addBack(error);
      var first = options.querySelector('button');
      if (first) first.focus();
      return;
    }

    var input = document.createElement('input');
    input.className = 'hwa-input';
    input.type = q.type;
    input.value = answers[q.key] || (q.key === 'room' ? detectedRoom : '');
    if (q.placeholder) input.placeholder = q.placeholder;
    if (q.type === 'date') input.min = new Date().toISOString().slice(0, 10);
    input.setAttribute('aria-label', q.label);
    body.appendChild(input);

    var actions = el('div', 'hwa-actions');
    actions.appendChild(backButton());
    var next = el('button', 'hwa-next', 'Next');
    next.type = 'button';
    next.addEventListener('click', function () {
      var value = input.value.trim();
      if (!value) {
        error.textContent = q.type === 'date' ? 'Please choose a move-in date.' : 'Please enter your name.';
        input.focus();
        return;
      }
      answer(value);
    });
    input.addEventListener('keydown', function (event) {
      if (event.key === 'Enter') next.click();
    });
    actions.appendChild(next);
    body.appendChild(actions);
    body.appendChild(error);
    input.focus();
    body.scrollTop = body.scrollHeight;
  }
  function backButton() {
    var back = el('button', 'hwa-back', step ? '← Back' : '');
    back.type = 'button';
    back.disabled = !step;
    back.addEventListener('click', function () { if (step) { step--; render(); } });
    return back;
  }
  function addBack(error) {
    var actions = el('div', 'hwa-actions');
    actions.appendChild(backButton());
    body.appendChild(actions);
    body.appendChild(error);
    body.scrollTop = body.scrollHeight;
  }
  function answer(value) {
    answers[questions[step].key] = value;
    step++;
    render();
  }
  function renderSummary() {
    addHistory();
    body.appendChild(el('p', 'hwa-msg', 'Thanks! Please check your answers, then send them to Homelyo on WhatsApp.'));
    var summary = el('p', 'hwa-msg');
    questions.forEach(function (q, index) {
      if (index) summary.appendChild(document.createElement('br'));
      summary.appendChild(el('strong', '', q.label + ': '));
      summary.appendChild(document.createTextNode(answers[q.key] || ''));
    });
    body.appendChild(summary);

    var actions = el('div', 'hwa-actions');
    actions.appendChild(backButton());
    var restart = el('button', 'hwa-back', 'Start again');
    restart.type = 'button';
    restart.addEventListener('click', function () { answers = {}; step = 0; render(); });
    actions.appendChild(restart);
    body.appendChild(actions);

    var send = el('button', 'hwa-send', 'Send on WhatsApp');
    send.type = 'button';
    send.addEventListener('click', function () {
      var text = 'Hello Homelyo, I would like to enquire about a room in Berlin Lichtenrade.\n\n' +
        questions.map(function (q) { return q.label + ': ' + (answers[q.key] || ''); }).join('\n') +
        '\n\nCould you please share availability?';
      window.open('https://wa.me/' + PHONE + '?text=' + encodeURIComponent(text), '_blank', 'noopener');
    });
    body.appendChild(send);
    body.appendChild(el('p', 'hwa-note', 'Nothing is sent until you tap Send on WhatsApp.'));
    send.focus();
    body.scrollTop = body.scrollHeight;
  }
})();
