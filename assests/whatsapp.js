// Homelyo WhatsApp enquiry button (+49 1512 4905750)
(function () {
  if (document.getElementById('homelyo-whatsapp')) return;
  var room = (document.title.match(/KE[1-4]/i) || [''])[0].toUpperCase();
  var text = 'Hello Homelyo, I am interested in ' +
    (room ? 'room ' + room : 'a room') +
    ' in Berlin Lichtenrade. Could you please share availability?';
  var a = document.createElement('a');
  a.id = 'homelyo-whatsapp';
  a.href = 'https://wa.me/4915124905750?text=' + encodeURIComponent(text);
  a.target = '_blank';
  a.rel = 'noopener';
  a.setAttribute('aria-label', 'Enquire on WhatsApp');
  a.textContent = 'WhatsApp enquiry';
  a.style.cssText = 'position:fixed;right:16px;bottom:16px;z-index:9999;' +
    'background:#25D366;color:#fff;font:600 15px system-ui,sans-serif;' +
    'padding:12px 18px;border-radius:999px;text-decoration:none;' +
    'box-shadow:0 4px 16px rgba(0,0,0,.25)';
  document.body.appendChild(a);
})();
