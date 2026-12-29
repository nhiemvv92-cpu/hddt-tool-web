/* Module "Truyền file": tải file lên Gofile ngay từ trình duyệt, hiện link kèm nút Copy.
   Dùng chung cho bản HDDT trên máy (sau đăng nhập) và bản trang web công khai (không cần đăng nhập). */
(function () {
  'use strict';

  var MANUAL = [
    ['Wormhole', 'https://wormhole.app/'],
    ['TransferNow', 'https://www.transfernow.net/en'],
    ['Transfer.it', 'https://transfer.it/start']
  ];

  function fmt(b) {
    if (b < 1024) return b + ' B';
    var u = ['KB', 'MB', 'GB', 'TB'], i = -1;
    do { b /= 1024; i++; } while (b >= 1024 && i < 3);
    return b.toFixed(b < 10 ? 2 : 1) + ' ' + u[i];
  }
  function el(tag, cls, txt) {
    var e = document.createElement(tag);
    if (cls) e.className = cls;
    if (txt !== undefined) e.textContent = txt;
    return e;
  }

  // Gửi file bằng XHR để có thanh tiến độ. Trả về Promise<{page}>
  function xhrUpload(url, file, onProg) {
    return new Promise(function (res, rej) {
      var x = new XMLHttpRequest(), fd = new FormData();
      fd.append('file', file, file.name);
      x.open('POST', url);
      x.upload.onprogress = function (e) { if (e.lengthComputable) onProg(e.loaded / e.total); };
      x.onerror = function () { rej(new Error('net')); };
      x.onload = function () {
        var j;
        try { j = JSON.parse(x.responseText); } catch (e) { return rej(new Error('bad')); }
        var p = j && j.data && j.data.downloadPage;
        if (j && j.status === 'ok' && typeof p === 'string' && /^https:\/\/gofile\.io\//.test(p)) res({ page: p });
        else rej(new Error('bad'));
      };
      x.send(fd);
    });
  }
  // Cách 1: hỏi máy chủ tốt nhất rồi tải lên; cách 2: địa chỉ tải lên chung
  function upload(file, onProg) {
    return fetch('https://api.gofile.io/servers').then(function (r) { return r.json(); }).then(function (j) {
      var s = j && j.data && j.data.servers && j.data.servers[0] && j.data.servers[0].name;
      if (!s || !/^[a-z0-9-]+$/i.test(s)) throw new Error('srv');
      return xhrUpload('https://' + s + '.gofile.io/contents/uploadfile', file, onProg);
    }).catch(function () {
      onProg(0);
      return xhrUpload('https://upload.gofile.io/uploadfile', file, onProg);
    });
  }

  function manualLinks(cls) {
    var fb = el('div', cls || 'tf-fb');
    MANUAL.forEach(function (s, i) {
      var a = el('a', 'tf-alt', (cls ? '' : (i + 1) + '. ') + s[0]);
      a.href = s[1]; a.target = '_blank'; a.rel = 'noopener noreferrer';
      fb.appendChild(a);
    });
    return fb;
  }

  function mount(host) {
    var drop = el('label', 'tf-drop');
    drop.htmlFor = 'tf-file';
    drop.appendChild(el('b', null, 'Bấm để chọn file'));
    drop.appendChild(el('span', null, 'hoặc kéo thả file vào đây (chọn được nhiều file)'));
    var input = document.createElement('input');
    input.type = 'file'; input.id = 'tf-file'; input.multiple = true; input.hidden = true;
    var list = el('div', 'tf-list');

    host.appendChild(el('h2', null, 'Truyền file nhanh'));
    host.appendChild(el('p', 'intro', 'Chọn file, chờ tải lên xong, bấm “Copy link” rồi gửi link cho người cần nhận.'));
    host.appendChild(drop); host.appendChild(input); host.appendChild(list);

    var man = el('div', 'tf-item');
    man.appendChild(el('div', 'tf-name', 'Hoặc tải lên thủ công bằng trang khác'));
    man.appendChild(el('div', 'tf-meta', 'Mở trang, kéo file vào, chờ xong rồi copy link của trang đó để gửi.'));
    man.appendChild(manualLinks());
    host.appendChild(man);

    host.appendChild(el('div', 'note', 'Lưu ý: file được tải lên dịch vụ Gofile. Bất kỳ ai có link đều tải được file, vì vậy chỉ gửi link cho người cần nhận. Đừng gửi file chứa thông tin bí mật nếu chưa được phép.'));

    function addItem(file) {
      var box = el('div', 'tf-item'), nm = el('div', 'tf-name', file.name),
          mt = el('div', 'tf-meta', fmt(file.size) + ' · đang tải lên…');
      var bar = el('div', 'tf-bar'), fill = document.createElement('i'); bar.appendChild(fill);
      box.appendChild(nm); box.appendChild(mt); box.appendChild(bar);
      list.insertBefore(box, list.firstChild);
      upload(file, function (p) {
        fill.style.width = Math.round(p * 100) + '%';
        mt.textContent = fmt(file.size) + ' · đang tải lên ' + Math.round(p * 100) + '%';
      }).then(function (r) {
        bar.remove();
        mt.textContent = ''; mt.appendChild(el('span', 'tf-ok', 'Đã tải lên xong · ' + fmt(file.size)));
        var row = el('div', 'tf-row'), inp = document.createElement('input');
        inp.type = 'text'; inp.readOnly = true; inp.value = r.page;
        var cp = el('button', 'btn primary tf-copy', 'Copy link'); cp.type = 'button';
        cp.onclick = function () {
          function done() { cp.textContent = 'Đã copy ✓'; }
          function legacy() { inp.select(); try { document.execCommand('copy'); } catch (e) { /* bỏ qua */ } done(); }
          if (navigator.clipboard && navigator.clipboard.writeText) navigator.clipboard.writeText(r.page).then(done, legacy);
          else legacy();
        };
        row.appendChild(inp); row.appendChild(cp); box.appendChild(row);
        inp.addEventListener('focus', function () { inp.select(); });
      }).catch(function () {
        bar.remove(); mt.textContent = fmt(file.size);
        box.appendChild(el('div', 'tf-err', 'Không tải lên được (mạng chặn hoặc dịch vụ đang lỗi). Hãy thử lại, hoặc dùng một trong các trang dưới đây rồi gửi link của trang đó:'));
        box.appendChild(manualLinks());
      });
    }
    function take(files) { for (var i = 0; i < files.length; i++) addItem(files[i]); }
    input.addEventListener('change', function (e) { take(e.target.files); e.target.value = ''; });
    ['dragenter', 'dragover'].forEach(function (t) {
      drop.addEventListener(t, function (e) { e.preventDefault(); drop.classList.add('over'); });
    });
    ['dragleave', 'drop'].forEach(function (t) {
      drop.addEventListener(t, function (e) { e.preventDefault(); drop.classList.remove('over'); });
    });
    drop.addEventListener('drop', function (e) { if (e.dataTransfer && e.dataTransfer.files) take(e.dataTransfer.files); });
  }

  window.HDDT_TF = { mount: mount };
})();
