/* ==========================================================
   貼り付けた画像の表示幅を 80% に固定する
   (Redmine 7.0 用。標準の「画像を貼り付け/ドロップ」の機能が対象)

   View customize の設定:
     パスのパターン       :(空欄)
     プロジェクトのパターン:(空欄)
     挿入位置             :全ページのヘッダ
     種別                 :JavaScript

   Redmine は、クリップボードから貼った画像に、元画像の幅(px)を付けて入れる。
     CommonMark:<img style="width: 511px;" src="clipboard-….png"><br>
     Textile   :!{width: 511px}.clipboard-….png!
   これを width: 80% に置き換えて入れる。

   - 対象は、クリップボードから貼った画像だけ(ファイルをドロップした画像は今まで通り)
   - 80% は、本文の幅に対する割合。変えたいときは WIDTH を書き換える
   - すでに書いてある画像は変わらない(これから貼る画像から適用)
   ========================================================== */
(function () {
  'use strict';

  var WIDTH = '80%';

  function install() {
    var original = window.getInlineAttachmentMarkup;
    if (typeof original !== 'function' || original.vcPatched) return;

    var patched = function (file) {
      return Promise.resolve(original.apply(this, arguments)).then(function (markup) {
        if (typeof markup !== 'string') return markup;
        return markup
          .replace(/^<img style="width: \d+px;"/, '<img style="width: ' + WIDTH + ';"')
          .replace(/^!\{width: \d+px\}\./, '!{width: ' + WIDTH + '}.');
      });
    };
    patched.vcPatched = true;
    window.getInlineAttachmentMarkup = patched;
  }

  // 画像の貼り付けの処理(attachments.js)は、このスクリプトより後に読み込まれるので、読み込み後に差し替える
  if (document.readyState === 'loading') {
    document.addEventListener('DOMContentLoaded', install);
  } else {
    install();
  }
})();
