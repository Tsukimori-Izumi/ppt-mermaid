/* Mermaid for PPT - test add-in 0.1
   Focus: sideload -> pane opens -> render -> insert PNG into slide.
   Source re-edit storage is intentionally out of scope for 0.1. */
"use strict";
var samples = {
  flow: "flowchart TD\n    A[開始] --> B{電圧は閾値以上か}\n    B -->|はい| C[切替指令を出す]\n    B -->|いいえ| D[現状維持]\n    C --> E[完了]\n    D --> E",
  seq: "sequenceDiagram\n    participant U as 利用者\n    participant S as システム\n    U->>S: 要求\n    S-->>U: 応答",
  lr: "flowchart LR\n    A[入力] --> B[処理]\n    B --> C[出力]"
};
var currentSvg = "";
var inOffice = false;

function $(id) { return document.getElementById(id); }
function setStatus(t) { $("status").textContent = t; }
function setErr(t) { $("err").textContent = t; }

function initMermaid() {
  mermaid.initialize({
    startOnLoad: false,
    theme: "default",
    securityLevel: "loose",
    flowchart: { htmlLabels: false },
    htmlLabels: false
  });
}

function svgWithSize(svg) {
  // mermaid svg carries viewBox but no width/height; canvas needs real size.
  var m = svg.match(/viewBox="([\d.\s-]+)"/);
  if (m) {
    var parts = m[1].trim().split(/\s+/);
    var w = parseFloat(parts[2]), h = parseFloat(parts[3]);
    if (w > 0 && h > 0) {
      svg = svg.replace("<svg ", '<svg width="' + w + '" height="' + h + '" ');
    }
  }
  return svg;
}

async function render() {
  var src = $("code").value;
  try {
    var out = await mermaid.render("d" + Date.now(), src);
    currentSvg = svgWithSize(out.svg);
    $("preview").innerHTML = currentSvg;
    setErr("");
  } catch (e) {
    currentSvg = "";
    setErr("描画エラー: " + (e && e.message ? e.message : e));
  }
}

function makePngBlob() {
  return new Promise(function (resolve, reject) {
    var url = URL.createObjectURL(new Blob([currentSvg], { type: "image/svg+xml;charset=utf-8" }));
    var img = new Image();
    img.onload = function () {
      try {
        var scale = 3;
        var canvas = document.createElement("canvas");
        canvas.width = img.width * scale;
        canvas.height = img.height * scale;
        var ctx = canvas.getContext("2d");
        ctx.fillStyle = "#ffffff";
        ctx.fillRect(0, 0, canvas.width, canvas.height);
        ctx.drawImage(img, 0, 0, canvas.width, canvas.height);
        URL.revokeObjectURL(url);
        canvas.toBlob(function (b) { b ? resolve(b) : reject(new Error("PNG化に失敗")); }, "image/png");
      } catch (ex) { reject(ex); }
    };
    img.onerror = function () { reject(new Error("SVGの読み込みに失敗")); };
    img.src = url;
  });
}

function blobToBase64(blob) {
  return new Promise(function (resolve, reject) {
    var r = new FileReader();
    r.onload = function () { resolve(String(r.result).split(",")[1]); };
    r.onerror = reject;
    r.readAsDataURL(blob);
  });
}

async function insertPng() {
  if (!currentSvg) { setErr("先に描画できるコードにしてください。"); return; }
  if (!inOffice) { setStatus("テストモード：PowerPointの外では挿入できません（PNG保存は使えます）。"); return; }
  try {
    setStatus("挿入中...");
    var blob = await makePngBlob();
    var b64 = await blobToBase64(blob);
    Office.context.document.setSelectedDataAsync(
      b64,
      { coercionType: Office.CoercionType.Image, imageLeft: 60, imageTop: 60, imageWidth: 560 },
      function (res) {
        if (res.status === Office.AsyncResultStatus.Succeeded) {
          setStatus("挿入できました。");
          setErr("");
        } else {
          setErr("挿入エラー: " + (res.error ? res.error.message : "不明"));
          setStatus("");
        }
      }
    );
  } catch (e) {
    setErr("挿入に失敗: " + (e && e.message ? e.message : e));
    setStatus("");
  }
}

async function savePng() {
  if (!currentSvg) { setErr("先に描画できるコードにしてください。"); return; }
  var blob = await makePngBlob();
  var a = document.createElement("a");
  a.href = URL.createObjectURL(blob);
  a.download = "diagram.png";
  a.click();
  setTimeout(function () { URL.revokeObjectURL(a.href); }, 4000);
}

window.addEventListener("DOMContentLoaded", function () {
  initMermaid();
  $("code").value = samples.flow;
  var timer;
  $("code").addEventListener("input", function () { clearTimeout(timer); timer = setTimeout(render, 400); });
  $("sample").addEventListener("change", function (e) { $("code").value = samples[e.target.value]; render(); });
  $("btnInsert").addEventListener("click", insertPng);
  $("btnPng").addEventListener("click", savePng);
  render();
  if (window.Office) {
    Office.onReady(function (info) {
      inOffice = !!(info && info.host);
      setStatus(inOffice ? ("接続先: " + info.host + " / そのまま挿入を試せます。") : "テストモード（ブラウザ表示）");
    });
  } else {
    setStatus("テストモード（ブラウザ表示）");
  }
});
