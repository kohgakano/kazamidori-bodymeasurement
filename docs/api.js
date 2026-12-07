// 画面から Google Apps Script のAPIを呼ぶための小さな仕組み。
// google.script.run と同じ書き方で呼べるようにしてあります。
(function () {
  async function call(fn, args) {
    const url = window.CFG && CFG.API_URL;
    if (!url || /ここを書き換える/.test(url)) throw new Error("config.js の API_URL が未設定です。");
    let res;
    try {
      // text/plain にすると、ブラウザの事前確認（プリフライト）が要らなくなります
      res = await fetch(url, { method: "POST", headers: { "Content-Type": "text/plain;charset=utf-8" }, body: JSON.stringify({ fn: fn, args: args }), redirect: "follow" });
    } catch (e) { throw new Error("通信できませんでした。電波の良いところで、もう一度お試しください。"); }
    let j;
    try { j = await res.json(); } catch (e) { throw new Error("サーバーから正しい返事がありませんでした。しばらくしてからもう一度お試しください。"); }
    if (!j.ok) throw new Error(j.error || "失敗しました。");
    return j.result;
  }
  function make(h) {
    return new Proxy({}, { get: function (_, name) {
      if (name === "withSuccessHandler") return function (f) { return make({ s: f, f: h.f }); };
      if (name === "withFailureHandler") return function (f) { return make({ s: h.s, f: f }); };
      return function () {
        const args = Array.prototype.slice.call(arguments);
        call(String(name), args).then(
          function (r) { try { if (h.s) h.s(r); } catch (e) { console.error(e); } },
          function (e) { if (h.f) h.f(e); else console.error(e); });
      };
    } });
  }
  window.google = { script: { run: make({}) } };
})();
