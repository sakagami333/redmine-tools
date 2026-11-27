/* ==========================================================
   編集ツールバー:「折りたたみ(展開)」マクロを入れるボタンを追加する
   (Redmine 7.0 用。コードハイライト </> のボタンの右に置く)

   View customize の設定:
     パスのパターン       :(空欄)
     プロジェクトのパターン:(空欄)
     挿入位置             :全ページのヘッダ
     種別                 :JavaScript

   ボタンを押したときの動き:
     - 文字を選んで押す   → 選んだ部分を折りたたみで囲み、見出しの文字を選択状態にする
     - 何も選ばずに押す   → 折りたたみの雛形を入れ、中身の部分を選択状態にする

     {{collapse(詳細を表示)
     ここに折りたたむ内容を書く
     }}

   画面では「詳細を表示」のリンクだけが表示され、クリックすると中身が開く。
   見出しの文字にカンマ(,)は使えない(マクロの区切りと見なされるため)。
   ========================================================== */
(function () {
  'use strict';

  var TITLE = '折りたたみ(展開)';
  var DEFAULT_LABEL = '詳細を表示';
  var PLACEHOLDER = 'ここに折りたたむ内容を書く';

  // ボタンのアイコン(上下から中央の線へ向かう矢印=折りたたみ。Redmine 7.0 の他のアイコンと同じ線の太さ)
  var ICON =
    'data:image/svg+xml;utf8,' +
    encodeURIComponent(
      '<svg xmlns="http://www.w3.org/2000/svg" width="16" height="16" viewBox="0 0 24 24" ' +
        'fill="none" stroke="#333" stroke-width="2" stroke-linecap="round" stroke-linejoin="round">' +
        '<path d="M12 3v6l3 -3m-6 0l3 3"/><path d="M12 21v-6l3 3m-6 0l3 -3"/>' +
        '<path d="M4 12h1"/><path d="M9 12h1"/><path d="M14 12h1"/><path d="M19 12h1"/></svg>'
    );

  function addStyle() {
    if (document.getElementById('vc-collapse-style')) return;
    var style = document.createElement('style');
    style.id = 'vc-collapse-style';
    style.textContent = '.jstElements button.jstb_vc_collapse { background-image: url("' + ICON + '"); }';
    document.head.appendChild(style);
  }

  // 選択範囲を text に置き換え、置き換え後の [selStart, selEnd] を選択する(元に戻す操作も効くように)
  function replaceSelection(textarea, text, selStart, selEnd) {
    var start = textarea.selectionStart;
    textarea.focus();
    var ok = false;
    try {
      ok = document.execCommand('insertText', false, text);
    } catch (e) {
      ok = false;
    }
    if (!ok) {
      textarea.setRangeText(text, start, textarea.selectionEnd, 'end');
      textarea.dispatchEvent(new Event('input', { bubbles: true }));
    }
    textarea.setSelectionRange(start + selStart, start + selEnd);
  }

  // 前後に空行を1つずつ確保する(マクロを独立した段落にして、表示が崩れないように)
  function blankBefore(before) {
    if (!before || /\n\n$/.test(before)) return '';
    return /\n$/.test(before) ? '\n' : '\n\n';
  }
  function blankAfter(after) {
    if (!after || /^\n\n/.test(after)) return '';
    return /^\n/.test(after) ? '\n' : '\n\n';
  }

  function insertCollapse(textarea) {
    if (!textarea) return;
    var value = textarea.value;
    var start = textarea.selectionStart;
    var end = textarea.selectionEnd;

    if (start === end) {
      // 何も選んでいない:文を途中で切らないよう、今の行の末尾に入れる
      var lineEnd = value.indexOf('\n', start);
      start = end = lineEnd === -1 ? value.length : lineEnd;
    } else {
      // 選択の末尾の改行は、折りたたみの外に残す
      while (end > start && value.charAt(end - 1) === '\n') end--;
    }
    textarea.setSelectionRange(start, end);

    var before = value.substring(0, start);
    var after = value.substring(end);
    var selected = value.substring(start, end);

    var pre = blankBefore(before);
    var post = blankAfter(after);
    var head = '{{collapse(' + DEFAULT_LABEL + ')\n';
    var body = selected || PLACEHOLDER;
    var text = pre + head + body + '\n}}' + post;

    if (selected) {
      // 中身はもう決まっているので、見出しの文字を選択(そのまま打てば変えられる)
      var labelStart = pre.length + '{{collapse('.length;
      replaceSelection(textarea, text, labelStart, labelStart + DEFAULT_LABEL.length);
    } else {
      // 中身の雛形を選択(そのまま打てば中身を書ける)
      var bodyStart = pre.length + head.length;
      replaceSelection(textarea, text, bodyStart, bodyStart + PLACEHOLDER.length);
    }
  }

  // 各ツールバーの「コードハイライト」ボタンの右に、折りたたみのボタンを足す
  function addButtons() {
    document.querySelectorAll('.jstElements').forEach(function (bar) {
      if (bar.querySelector('button.jstb_vc_collapse')) return;
      var anchor = bar.querySelector('button.jstb_precode');
      if (!anchor) return;

      var button = document.createElement('button');
      button.type = 'button';
      button.tabIndex = 200;
      button.className = 'jstb_vc_collapse';
      button.title = TITLE;
      var label = document.createElement('span');
      label.textContent = TITLE;
      button.appendChild(label);
      button.onclick = function () {
        var block = button.closest('.jstBlock');
        insertCollapse(block && block.querySelector('textarea'));
        return false;
      };
      anchor.parentNode.insertBefore(button, anchor.nextSibling);
    });
  }

  function start() {
    addStyle();
    addButtons();
    // 後から表示される編集欄(コメントの編集など)にも足す
    new MutationObserver(function (mutations) {
      for (var i = 0; i < mutations.length; i++) {
        if (mutations[i].addedNodes.length) {
          addButtons();
          return;
        }
      }
    }).observe(document.body, { childList: true, subtree: true });
  }

  if (document.readyState === 'loading') {
    document.addEventListener('DOMContentLoaded', start);
  } else {
    start();
  }
})();
