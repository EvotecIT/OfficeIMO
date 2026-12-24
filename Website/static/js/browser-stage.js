/* Page stage for browser tools that place things on a PDF page: signatures and form fields, plus picture inputs. */
(function () {
  'use strict';

  var MAX_PICTURE_BYTES = 25 * 1024 * 1024;
  var MAX_PICTURE_SIDE = 1600;

  function clamp(value, low, high) { return Math.max(low, Math.min(high, value)); }
  function button(el, className, text, handler) {
    var node = el('button', className, text);
    node.type = 'button';
    node.addEventListener('click', handler);
    return node;
  }

  // ---------------------------------------------------------------- pictures
  function canvasOf(width, height) {
    var canvas = document.createElement('canvas');
    canvas.width = Math.max(1, Math.round(width));
    canvas.height = Math.max(1, Math.round(height));
    return canvas;
  }

  /* Decodes a picture with the browser, so its orientation is applied, and draws it no larger than needed. */
  function decode(file) {
    return new Promise(function (resolve, reject) {
      if (file.size > MAX_PICTURE_BYTES) { reject(new Error('That picture is larger than 25 MB.')); return; }
      var url = URL.createObjectURL(file);
      var image = new Image();
      image.onload = function () {
        URL.revokeObjectURL(url);
        // An SVG without a size reports 0; give it a sensible one.
        var width = image.naturalWidth || 800, height = image.naturalHeight || 400;
        var scale = Math.min(1, MAX_PICTURE_SIDE / Math.max(width, height));
        var canvas = canvasOf(width * scale, height * scale);
        canvas.getContext('2d').drawImage(image, 0, 0, canvas.width, canvas.height);
        resolve(canvas);
      };
      image.onerror = function () { URL.revokeObjectURL(url); reject(new Error('This browser can’t open that picture. Use a PNG or JPEG file.')); };
      image.src = url;
    });
  }

  /* Turns light paper transparent and keeps the ink, with a soft edge between them. */
  function removePaper(source) {
    var canvas = canvasOf(source.width, source.height);
    var context = canvas.getContext('2d');
    context.drawImage(source, 0, 0);
    var data = context.getImageData(0, 0, canvas.width, canvas.height);
    var pixels = data.data;
    for (var i = 0; i < pixels.length; i += 4) {
      var light = (pixels[i] * 299 + pixels[i + 1] * 587 + pixels[i + 2] * 114) / 1000;
      if (light >= 215) pixels[i + 3] = 0;
      else if (light > 150) pixels[i + 3] = Math.round(pixels[i + 3] * (215 - light) / 65);
    }
    context.putImageData(data, 0, 0);
    return canvas;
  }

  /* Cuts empty margins away so the box on the page fits the ink. Returns null when nothing is drawn. */
  function trim(source) {
    var width = source.width, height = source.height;
    var pixels = source.getContext('2d').getImageData(0, 0, width, height).data;
    var left = width, top = height, right = -1, bottom = -1;
    for (var y = 0; y < height; y++) {
      for (var x = 0; x < width; x++) {
        if (pixels[(y * width + x) * 4 + 3] < 16) continue;
        if (x < left) left = x;
        if (x > right) right = x;
        if (y < top) top = y;
        if (y > bottom) bottom = y;
      }
    }
    if (right < 0) return null;
    var canvas = canvasOf(right - left + 1, bottom - top + 1);
    canvas.getContext('2d').drawImage(source, -left, -top);
    return canvas;
  }

  function toPng(canvas) {
    return new Promise(function (resolve, reject) {
      canvas.toBlob(function (blob) {
        if (!blob) { reject(new Error('The picture couldn’t be prepared.')); return; }
        blob.arrayBuffer().then(function (buffer) { resolve({ buffer: buffer, url: canvas.toDataURL('image/png'), width: canvas.width, height: canvas.height }); }, reject);
      }, 'image/png');
    });
  }

  function pictureField(options, label, onFile) {
    var el = options.element;
    var row = el('div', 'bt-picture');
    var link = el('label', 'bt-btn', label);
    var input = el('input', 'bt-visually-hidden');
    input.type = 'file';
    input.accept = 'image/png,image/jpeg,image/webp,image/svg+xml';
    link.appendChild(input);
    var note = el('span', 'bt-hint');
    note.setAttribute('role', 'status');
    row.appendChild(link);
    row.appendChild(note);
    var selection = 0;
    input.addEventListener('change', function () {
      var file = input.files && input.files[0];
      input.value = '';
      if (!file) return;
      var mine = ++selection;   // a slower, earlier picture must not replace this one
      note.textContent = 'Opening ' + file.name + '…';
      note.setAttribute('data-tone', '');
      decode(file).then(function (canvas) {
        if (mine !== selection) return;
        note.textContent = file.name;
        onFile(canvas);
      }).catch(function (error) {
        if (mine !== selection) return;
        note.textContent = error.message;
        note.setAttribute('data-tone', 'bad');
      });
    });
    return row;
  }

  /* A picture option, such as the logo of a watermark. */
  function picture(options) {
    var current = null, sequence = 0;
    var preview = options.element('img', 'bt-picture__preview');
    preview.alt = 'Chosen picture';
    preview.hidden = true;
    options.host.appendChild(pictureField(options, 'Choose a picture', function (canvas) {
      var mine = ++sequence;
      toPng(canvas).then(function (png) {
        if (mine !== sequence) return;
        current = png;
        preview.src = png.url;
        preview.hidden = false;
        options.changed();
      });
    }));
    options.host.appendChild(preview);
    return { picture: function () { return current; } };
  }

  // ---------------------------------------------------------------- one page of the staged PDF with a layer on top
  function pageView(options, shown, waiting) {
    var el = options.element;
    var wrap = el('div', 'bt-stage__view');
    var scroll = el('div', 'bt-stage__scroll');
    var sheet = el('div', 'bt-stage__sheet');
    var layer = el('div', 'bt-stage__layer');
    var nav = el('div', 'bt-pager__nav');
    var urls = [], cache = {}, page = 0, disposed = false, image = null;
    var previous = button(el, 'bt-icon-btn', '‹', function () { show(page - 1); });
    var next = button(el, 'bt-icon-btn', '›', function () { show(page + 1); });
    previous.setAttribute('aria-label', 'Previous page');
    next.setAttribute('aria-label', 'Next page');
    var label = el('span');
    label.setAttribute('role', 'status');
    nav.appendChild(previous); nav.appendChild(label); nav.appendChild(next);
    scroll.appendChild(sheet);
    wrap.appendChild(scroll);
    wrap.appendChild(nav);

    function put(node, requested) {
      if (disposed || requested !== page) return;
      sheet.innerHTML = '';
      sheet.classList.add('is-loaded');
      image = node;
      sheet.appendChild(node);
      sheet.appendChild(layer);
      shown(page);
    }
    function show(number) {
      page = clamp(number, 1, options.count);
      nav.hidden = options.count <= 1;
      label.textContent = 'Page ' + page + ' of ' + options.count;
      previous.disabled = page <= 1;
      next.disabled = page >= options.count;
      layer.innerHTML = '';
      if (cache[page]) { put(cache[page], page); return; }
      sheet.innerHTML = '';
      sheet.classList.remove('is-loaded');
      image = null;
      if (waiting) waiting();
      sheet.appendChild(el('span', 'bt-spinner'));
      var requested = page;
      options.engine.call('render', { source: 'input', index: 0, page: page, size: 1400 }).then(function (buffer) {
        if (disposed || options.generation !== options.currentGeneration()) return;
        if (!buffer || !buffer.byteLength) throw new Error('No image');
        var node = el('img');
        node.alt = 'Page ' + requested;
        node.draggable = false;
        node.onload = function () { cache[requested] = node; put(node, requested); };
        node.src = URL.createObjectURL(new Blob([buffer], { type: 'image/png' }));
        urls.push(node.src);
      }).catch(function () {
        if (disposed || requested !== page) return;
        sheet.innerHTML = '';
        sheet.appendChild(el('p', 'bt-hint', 'This page can’t be shown here, so nothing can be placed on it.'));
      });
    }
    return {
      node: wrap, layer: layer, show: show,
      page: function () { return page; },
      ratio: function () { return image ? image.naturalWidth / image.naturalHeight : 0; },
      dispose: function () { disposed = true; urls.forEach(function (url) { URL.revokeObjectURL(url); }); urls = []; }
    };
  }

  // ---------------------------------------------------------------- signature
  var HANDS = [
    { label: 'Flowing', font: 'italic 96px "Snell Roundhand", "Segoe Script", "Dancing Script", "Brush Script MT", cursive' },
    { label: 'Handwritten', font: '96px "Bradley Hand", "Segoe Print", "Ink Free", "Comic Sans MS", cursive' },
    { label: 'Formal', font: 'italic 96px Georgia, "Times New Roman", serif' }
  ];
  var INKS = [{ label: 'Black', color: '#111827' }, { label: 'Blue', color: '#1d3fae' }];

  function signature(options) {
    var el = options.element;
    var host = options.host;
    var way = 'draw', ink = INKS[0].color, hand = 0, sequence = 0, disposed = false;
    var strokes = [], typed = '', uploaded = null, dropPaper = true;
    var current = null;      // the finished picture
    var places = {};         // page number -> { x, y, width } as fractions of the page, and the page's width / height
    var unplaced = false;    // a new picture waits for its first page
    var wrap = el('div', 'bt-stage');
    host.appendChild(wrap);

    var notice = el('p', 'bt-hint', 'This puts a picture of your signature on the page. It is not a certificate signature, so it can’t prove who signed or show later changes. ');
    var more = el('a', null, 'See the difference');
    more.href = '/pdf/sign-pdf/#is-this-the-right-kind-of-signature';
    more.target = '_blank';
    more.rel = 'noopener';
    notice.appendChild(more);
    wrap.appendChild(notice);
    wrap.appendChild(el('h2', 'bt-stage__title', '1. Make your signature'));
    var tabs = el('div', 'bt-stage__tabs');
    tabs.setAttribute('role', 'group');
    tabs.setAttribute('aria-label', 'How to make the signature');
    wrap.appendChild(tabs);
    var panels = {};
    [['draw', 'Draw'], ['type', 'Type'], ['upload', 'Use a picture']].forEach(function (entry) {
      var tab = button(el, 'bt-chip', entry[1], function () { way = entry[0]; sync(); make(); });
      tab.setAttribute('data-way', entry[0]);
      tabs.appendChild(tab);
      panels[entry[0]] = el('div', 'bt-stage__panel');
      wrap.appendChild(panels[entry[0]]);
    });

    // Draw
    var pad = el('canvas', 'bt-sign-pad');
    pad.setAttribute('role', 'img');
    pad.setAttribute('aria-label', 'Drawing area. Draw your signature with a mouse, finger or pen, or choose Type to use the keyboard.');
    panels.draw.appendChild(pad);
    var padTools = el('div', 'bt-stage__row');
    var undo = button(el, 'bt-chip', 'Undo', function () { strokes.pop(); draw(); make(); });
    var clear = button(el, 'bt-chip', 'Clear', function () { strokes = []; draw(); make(); });
    padTools.appendChild(undo); padTools.appendChild(clear);
    panels.draw.appendChild(padTools);

    // Type
    var nameField = el('label', 'bt-field');
    nameField.appendChild(el('span', null, 'Your name'));
    var name = el('input');
    name.type = 'text';
    name.maxLength = 60;
    name.autocomplete = 'off';
    nameField.appendChild(name);
    panels.type.appendChild(nameField);
    var hands = el('div', 'bt-stage__row');
    hands.setAttribute('role', 'group');
    hands.setAttribute('aria-label', 'Lettering');
    HANDS.forEach(function (choice, index) {
      var pick = button(el, 'bt-chip', choice.label, function () { hand = index; sync(); make(); });
      pick.style.font = choice.font.replace('96px', '18px');
      hands.appendChild(pick);
    });
    panels.type.appendChild(hands);
    name.addEventListener('input', function () { typed = name.value.trim(); make(); });

    // Upload
    panels.upload.appendChild(pictureField(options, 'Choose a picture of your signature', function (canvas) { uploaded = canvas; make(); }));
    var paper = el('label', 'bt-check');
    var paperBox = el('input');
    paperBox.type = 'checkbox';
    paperBox.checked = true;
    var paperText = el('span');
    paperText.appendChild(el('b', null, 'Remove the white paper'));
    paperText.appendChild(el('small', null, 'Keeps only the ink, so the page shows through.'));
    paper.appendChild(paperBox); paper.appendChild(paperText);
    paperBox.addEventListener('change', function () { dropPaper = paperBox.checked; make(); });
    panels.upload.appendChild(paper);

    var inks = el('div', 'bt-stage__row');
    inks.setAttribute('role', 'group');
    inks.setAttribute('aria-label', 'Ink');
    INKS.forEach(function (choice) {
      var pick = button(el, 'bt-chip bt-ink', choice.label, function () { ink = choice.color; sync(); draw(); make(); });
      pick.style.setProperty('--bt-ink', choice.color);
      inks.appendChild(pick);
    });
    wrap.appendChild(inks);

    wrap.appendChild(el('h2', 'bt-stage__title', '2. Put it on the page'));
    var guide = el('p', 'bt-hint');
    guide.setAttribute('role', 'status');
    wrap.appendChild(guide);
    // Nothing can be placed while a page loads, because its shape isn’t known yet.
    var view = pageView(options, placeBox, placeBox);
    wrap.appendChild(view.node);
    var again = button(el, 'bt-btn', 'Put the signature on this page too', function () { addPlace(view.page()); placeBox(); options.changed(); });
    wrap.appendChild(again);

    function sync() {
      Array.prototype.forEach.call(tabs.children, function (tab) { tab.setAttribute('aria-pressed', String(tab.getAttribute('data-way') === way)); });
      Object.keys(panels).forEach(function (key) { panels[key].hidden = key !== way; });
      Array.prototype.forEach.call(hands.children, function (pick, index) { pick.setAttribute('aria-pressed', String(index === hand)); });
      Array.prototype.forEach.call(inks.children, function (pick, index) { pick.setAttribute('aria-pressed', String(INKS[index].color === ink)); });
      inks.hidden = way === 'upload';
      if (way === 'draw') draw();
    }

    function paint(context, width, height) {
      context.lineCap = context.lineJoin = 'round';
      context.strokeStyle = context.fillStyle = ink;
      context.lineWidth = Math.max(2, height / 60);
      strokes.forEach(function (points) {
        context.beginPath();
        if (points.length < 2) { context.arc(points[0].x * width, points[0].y * height, context.lineWidth / 2, 0, Math.PI * 2); context.fill(); return; }
        context.moveTo(points[0].x * width, points[0].y * height);
        for (var i = 1; i < points.length - 1; i++) {
          context.quadraticCurveTo(points[i].x * width, points[i].y * height, (points[i].x + points[i + 1].x) / 2 * width, (points[i].y + points[i + 1].y) / 2 * height);
        }
        context.lineTo(points[points.length - 1].x * width, points[points.length - 1].y * height);
        context.stroke();
      });
    }
    function draw() {
      var box = pad.getBoundingClientRect();
      undo.disabled = clear.disabled = strokes.length === 0;
      if (!box.width) return;
      var scale = window.devicePixelRatio || 1;
      pad.width = Math.round(box.width * scale);
      pad.height = Math.round(box.height * scale);
      paint(pad.getContext('2d'), pad.width, pad.height);
    }
    var active = null;
    function point(event) {
      var box = pad.getBoundingClientRect();
      return { x: clamp((event.clientX - box.left) / box.width, 0, 1), y: clamp((event.clientY - box.top) / box.height, 0, 1) };
    }
    pad.addEventListener('pointerdown', function (event) {
      if (event.button) return;
      event.preventDefault();
      pad.setPointerCapture(event.pointerId);
      active = [point(event)];
      strokes.push(active);
      draw();
    });
    pad.addEventListener('pointermove', function (event) {
      if (!active) return;
      var events = event.getCoalescedEvents ? event.getCoalescedEvents() : [];
      (events.length ? events : [event]).forEach(function (step) { active.push(point(step)); });
      draw();
    });
    ['pointerup', 'pointercancel'].forEach(function (type) { pad.addEventListener(type, function () { if (active) { active = null; make(); } }); });

    /* Builds the finished picture from whichever way is chosen. */
    function make() {
      var mine = ++sequence;
      var source = null;
      if (way === 'draw' && strokes.length) {
        var box = pad.getBoundingClientRect();
        source = canvasOf(1200, 1200 * (box.height / box.width || 0.35));
        paint(source.getContext('2d'), source.width, source.height);
      } else if (way === 'type' && typed) {
        var measure = canvasOf(1, 1).getContext('2d');
        measure.font = HANDS[hand].font;
        source = canvasOf(Math.min(measure.measureText(typed).width + 120, 4000), 260);
        var context = source.getContext('2d');
        context.font = HANDS[hand].font;
        context.fillStyle = ink;
        context.textBaseline = 'middle';
        context.fillText(typed, 60, 130, source.width - 120);
      } else if (way === 'upload' && uploaded) {
        source = dropPaper ? removePaper(uploaded) : uploaded;
      }
      var finished = source && trim(source);
      if (!finished) { current = null; placeBox(); options.changed(); return; }
      toPng(finished).then(function (png) {
        if (mine !== sequence || disposed) return;
        current = png;
        unplaced = !Object.keys(places).length;
        placeBox();
        options.changed();
      });
    }

    // Pages of one file can differ in shape, so every place keeps the shape of its own page.
    function heightOf(place) { return place.width * place.ratio * current.height / current.width; }
    function fit(place) {
      place.width = clamp(place.width, 0.03, 1);
      if (heightOf(place) > 1) place.width = place.width / heightOf(place);
      place.x = clamp(place.x, 0, 1 - place.width);
      place.y = clamp(place.y, 0, Math.max(0, 1 - heightOf(place)));
    }
    function addPlace(page) { places[page] = { x: 0.58, y: 0.8, width: 0.28, ratio: view.ratio() }; }

    function placeBox() {
      if (disposed) return;
      view.layer.innerHTML = '';
      var page = view.page();
      // The page's shape is known once its picture has loaded, and this runs again then.
      if (current && unplaced && view.ratio()) { addPlace(page); unplaced = false; options.changed(); }
      var place = places[page];
      again.hidden = !current || !!place || !view.ratio();
      guide.textContent = !current ? 'Make a signature first, then it appears on the page.'
        : place ? 'Drag it where it belongs. Pull the corner to resize it.' : 'There is no signature on this page.';
      if (!current || !place || !view.ratio()) return;
      var box = el('div', 'bt-sign-box');
      box.tabIndex = 0;
      box.setAttribute('role', 'group');
      box.setAttribute('aria-label', 'Signature on page ' + page + '. Move it with the arrow keys, resize it with plus and minus, remove it with Delete.');
      var image = el('img');
      image.src = current.url;
      image.alt = '';
      image.draggable = false;
      var grip = el('span', 'bt-sign-box__grip');
      var removeIt = button(el, 'bt-sign-box__remove', '×', function () { delete places[page]; placeBox(); options.changed(); });
      removeIt.setAttribute('aria-label', 'Remove the signature from page ' + page);
      box.appendChild(image); box.appendChild(grip); box.appendChild(removeIt);
      view.layer.appendChild(box);
      function lay() {
        fit(place);
        box.style.left = place.x * 100 + '%';
        box.style.top = place.y * 100 + '%';
        box.style.width = place.width * 100 + '%';
        box.style.height = heightOf(place) * 100 + '%';
      }
      lay();
      var from = null;
      box.addEventListener('pointerdown', function (event) {
        if (event.button || event.target === removeIt) return;
        event.preventDefault();
        box.focus({ preventScroll: true });
        box.setPointerCapture(event.pointerId);
        from = { x: event.clientX, y: event.clientY, place: { x: place.x, y: place.y, width: place.width }, resize: event.target === grip, moved: false };
      });
      box.addEventListener('pointermove', function (event) {
        if (!from) return;
        var area = view.layer.getBoundingClientRect();
        var dx = (event.clientX - from.x) / area.width, dy = (event.clientY - from.y) / area.height;
        if (dx || dy) from.moved = true;
        if (from.resize) place.width = clamp(from.place.width + dx, 0.03, 1 - place.x);
        else { place.x = from.place.x + dx; place.y = from.place.y + dy; }
        lay();
      });
      ['pointerup', 'pointercancel'].forEach(function (type) {
        box.addEventListener(type, function () { if (from && from.moved) options.changed(); from = null; });
      });
      box.addEventListener('keydown', function (event) {
        if (event.target !== box) return;
        var step = event.shiftKey ? 0.05 : 0.01;
        if (event.key === 'ArrowLeft') place.x -= step;
        else if (event.key === 'ArrowRight') place.x += step;
        else if (event.key === 'ArrowUp') place.y -= step;
        else if (event.key === 'ArrowDown') place.y += step;
        else if (event.key === '+' || event.key === '=') place.width += 0.02;
        else if (event.key === '-') place.width -= 0.02;
        else if (event.key === 'Delete' || event.key === 'Backspace') { event.preventDefault(); removeIt.click(); return; }
        else return;
        event.preventDefault();
        lay();
        options.changed();
      });
    }

    var resized = function () { if (way === 'draw') draw(); };
    window.addEventListener('resize', resized);
    sync();
    view.show(1);
    return {
      name: 'placements',
      page: function () { return Object.keys(places).map(Number).sort(function (a, b) { return a - b; })[0] || 1; },
      picture: function () { return current; },
      value: function () {
        if (!current) return { value: '', problem: way === 'draw' ? 'Draw your signature first.' : way === 'type' ? 'Type your name first.' : 'Choose a picture of your signature first.' };
        var pages = Object.keys(places);
        if (!pages.length) return { value: '', problem: 'Put the signature on a page first.' };
        return { value: JSON.stringify(pages.map(function (page) {
          var place = places[page];
          fit(place);
          return { page: Number(page), x: place.x, y: place.y, width: place.width, height: heightOf(place) };
        })), problem: '' };
      },
      dispose: function () { disposed = true; window.removeEventListener('resize', resized); view.dispose(); if (wrap.parentNode) wrap.parentNode.removeChild(wrap); }
    };
  }

  // ---------------------------------------------------------------- form
  function form(options) {
    var el = options.element;
    var wrap = el('div', 'bt-stage bt-stage--form');
    var note = el('p', 'bt-hint', 'Reading the form…');
    note.setAttribute('role', 'status');
    wrap.appendChild(note);
    options.host.appendChild(wrap);
    var fields = [], values = Object.create(null), disposed = false, loaded = false, failure = '', view = null, sizers = [];

    function same(a, b) { return JSON.stringify(a) === JSON.stringify(b); }
    function original(field) {
      if (field.kind !== 'checkbox' && field.kind !== 'radio') return field.values;
      return field.values.length && field.values[0] ? field.values : ['Off'];
    }
    function get(field) { return values[field.name] || original(field); }
    function set(field, value, from) {
      if (same(value, original(field))) delete values[field.name]; else values[field.name] = value;
      // One field can appear in several places, so keep the others in step.
      Array.prototype.forEach.call(view.layer.querySelectorAll('[data-field]'), function (other) {
        if (other !== from && other.btField === field) other.btShow();
      });
      describe();
      options.changed();
    }
    function describe() {
      var missing = fields.filter(function (field) { return field.required && fillable(field) && !get(field).join('').replace(/^Off$/, ''); }).length;
      var here = fields.filter(function (field) { return fillable(field) && field.widgets.some(function (widget) { return widget.place.page === view.page(); }); }).length;
      note.textContent = (here ? options.plural(here, 'field') + ' on this page. Click one and type.' : 'No fields on this page.') +
        (missing ? ' ' + options.plural(missing, 'required field') + ' still empty.' : '');
    }
    function fillable(field) { return !field.readOnly && ['text', 'checkbox', 'radio', 'combo', 'list'].indexOf(field.kind) >= 0; }

    /* A PDF counts whole characters, while maxlength counts an emoji as two. Takes away what was typed or pasted last. */
    function shorten(node, longest) {
      var extra = longest ? Array.from(node.value).length - longest : 0;
      if (extra <= 0) return;
      var caret = node.selectionStart;
      var before = Array.from(node.value.slice(0, caret)), after = Array.from(node.value.slice(caret));
      var kept = before.slice(0, Math.max(0, before.length - extra)).join('');
      node.value = kept + after.slice(0, longest).join('');
      node.setSelectionRange(kept.length, kept.length);
    }

    function control(field, widget, index) {
      var node;
      var id = 'bt-field-' + fields.indexOf(field);
      if (field.kind === 'checkbox' || field.kind === 'radio') {
        node = el('input');
        node.type = field.kind;
        node.name = id;
        node.btShow = function () { node.checked = get(field)[0] === widget.on; };
        node.addEventListener('change', function () { set(field, [node.checked ? widget.on : 'Off'], node); });
        if (!widget.on) node.disabled = true;
      } else if (field.kind === 'text' || (field.kind === 'combo' && field.editable)) {
        node = el(field.multiline ? 'textarea' : 'input');
        if (!field.multiline) node.type = field.password ? 'password' : 'text';
        node.autocomplete = 'off';
        node.btShow = function () { node.value = get(field)[0] || ''; };
        var typed = function (event) {
          if (event.isComposing) return;
          shorten(node, field.maxLength);
          set(field, [node.value], node);
        };
        node.addEventListener('input', typed);
        node.addEventListener('compositionend', typed);
        if (field.kind === 'combo') {
          var list = el('datalist');
          list.id = id + '-' + index;
          field.options.forEach(function (option) { list.appendChild(new Option(option.text, option.value)); });
          view.layer.appendChild(list);
          node.setAttribute('list', list.id);
        }
      } else {
        node = el('select');
        node.multiple = field.kind === 'list' && field.multiple;
        if (field.kind === 'list') node.size = Math.max(2, Math.min(field.options.length, 8));
        if (field.kind === 'combo' && !field.options.some(function (option) { return option.value === (field.values[0] || ''); })) node.appendChild(new Option('', field.values[0] || ''));
        field.options.forEach(function (option) { node.appendChild(new Option(option.text, option.value)); });
        node.btShow = function () {
          var chosen = get(field);
          Array.prototype.forEach.call(node.options, function (option) { option.selected = chosen.indexOf(option.value) >= 0; });
        };
        node.addEventListener('change', function () {
          set(field, Array.prototype.filter.call(node.options, function (option) { return option.selected; }).map(function (option) { return option.value; }), node);
        });
      }
      node.className = 'bt-pdf-field bt-pdf-field--' + field.kind;
      node.btField = field;
      node.setAttribute('data-field', field.name);
      var spoken = field.label;
      if ((field.kind === 'radio' || (field.kind === 'checkbox' && field.widgets.length > 1)) && widget.on) spoken += ': ' + widget.on;
      node.setAttribute('aria-label', spoken);
      node.title = spoken;
      if (field.required) node.setAttribute('aria-required', 'true');
      node.btShow();
      return node;
    }

    function overlay(page) {
      sizers = [];
      var spots = [];
      fields.filter(fillable).forEach(function (field) {
        field.widgets.forEach(function (widget, index) { if (widget.place.page === page) spots.push({ field: field, widget: widget, index: index }); });
      });
      // Tab order follows the page: rows from the top, then from the left.
      spots.sort(function (a, b) {
        var rows = a.widget.place.y - b.widget.place.y;
        return Math.abs(rows) > 0.008 ? rows : a.widget.place.x - b.widget.place.x;
      });
      spots.forEach(function (spot) {
        var place = spot.widget.place;
        var node = control(spot.field, spot.widget, spot.index);
        node.style.left = place.x * 100 + '%';
        node.style.top = place.y * 100 + '%';
        node.style.width = place.width * 100 + '%';
        node.style.height = place.height * 100 + '%';
        view.layer.appendChild(node);
        sizers.push(function () {
          var width = view.layer.clientWidth, height = view.layer.clientHeight;
          // About 10.5 pt on a page 595 pt wide, and never taller than the box.
          node.style.fontSize = Math.max(8, Math.min(width * 0.0176, place.height * height * (spot.field.multiline || spot.field.kind === 'list' ? 1 : 0.66))) + 'px';
        });
      });
      size();
      describe();
    }
    function size() { sizers.forEach(function (sizer) { sizer(); }); }
    window.addEventListener('resize', size);

    options.engine.call('run', { kind: options.kind, target: options.target, action: 'fields', options: {} }).then(function (result) {
      if (disposed || options.generation !== options.currentGeneration()) return;
      loaded = true;
      if (!result.ok || !result.form || !result.form.fields.some(fillable)) {
        failure = result.verdict.title + '. ' + result.verdict.detail;
        note.textContent = failure;
        note.setAttribute('data-tone', 'warn');
        options.changed();
        return;
      }
      fields = result.form.fields;
      if (result.form.hasXfa && !result.form.isSigned) wrap.appendChild(el('p', 'bt-hint', 'This form also holds Adobe XFA data. The copy keeps only the standard form, so every PDF app shows your answers.'));
      if (result.form.isSigned) wrap.appendChild(el('p', 'bt-hint', 'This PDF is digitally signed. Your answers are added after the signature, which stays in place.'));
      if (fields.some(function (field) { return field.kind === 'signature'; })) wrap.appendChild(el('p', 'bt-hint', 'The signature field stays empty: this tool doesn’t sign with a certificate.'));
      view = pageView(options, overlay);
      wrap.insertBefore(view.node, note.nextSibling);
      var pages = [];
      fields.filter(fillable).forEach(function (field) { field.widgets.forEach(function (widget) { pages.push(widget.place.page); }); });
      view.show(Math.min.apply(null, pages));
      options.changed();
    }).catch(function (error) {
      if (disposed) return;
      failure = error.message;
      note.textContent = failure;
      note.setAttribute('data-tone', 'bad');
      options.changed();
    });

    return {
      name: 'values',
      page: function () { return view ? view.page() : 1; },
      picture: function () { return null; },
      value: function (chosen) {
        if (failure) return { value: '', problem: failure };
        if (!loaded) return { value: '', problem: 'Reading the form…' };
        if (!Object.keys(values).length && chosen.flatten !== 'true') return { value: '', problem: 'Fill in at least one field.' };
        return { value: JSON.stringify(values), problem: '' };
      },
      dispose: function () { disposed = true; window.removeEventListener('resize', size); if (view) view.dispose(); if (wrap.parentNode) wrap.parentNode.removeChild(wrap); }
    };
  }

  window.OfficeIMOBrowserStage = { signature: signature, form: form, picture: picture };
})();
