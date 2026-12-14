/**
 * api.js — Lapisan Jaringan & Cache SWR (gas-scale-turbo2 + gas-pro-api)
 *   - POST text/plain;charset=utf-8 (tanpa CORS preflight OPTIONS)
 *   - Timeout 45 dtk + auto-retry untuk aksi BACA & SERVER_BUSY
 *   - Cache SWR 30 dtk + dedupe in-flight + epoch tulis + batcher per tik (maks 10)
 *   - Persistensi sessionStorage (F5 muat instan 0ms)
 *   - Sliding token update (tokenBaru) otomatis
 */
(function (root) {
  'use strict';

  var CFG = root.APP_CONFIG || {};
  var BACA = {
    'boot.init': 1,
    'initial.get': 1,
    'adk.get': 1,
    'shat3.get': 1,
    'monthly.get': 1,
    'pnbp.get': 1,
    'history.compare': 1,
    'paparan.baseline': 1,
    'auth.status': 1
  };

  function debounce(fn, ms) {
    var t;
    return function () {
      var a = arguments, s = this;
      clearTimeout(t);
      t = setTimeout(function () { fn.apply(s, a); }, ms);
    };
  }

  function jeda(ms) {
    return new Promise(function (ok) { setTimeout(ok, ms); });
  }

  function hashData(d) {
    var s = JSON.stringify(d), h = 5381;
    for (var i = 0; i < s.length; i++) h = ((h << 5) + h + s.charCodeAt(i)) | 0;
    return h;
  }

  function ApiError(code, message, fields) {
    this.code = code || 'SERVER';
    this.message = message || 'Terjadi kesalahan.';
    this.fields = fields || null;
  }
  ApiError.prototype = Object.create(Error.prototype);

  function getGasUrl() {
    var u = (CFG.GAS_API_URL || '').trim();
    if (!u || u.indexOf('TEMPEL_URL_EXEC') !== -1) return '';
    return u;
  }

  function getStoredToken() {
    try { return localStorage.getItem('dsb_op_token_v1') || ''; } catch (e) { return ''; }
  }

  function saveStoredToken(tok) {
    try {
      if (tok) localStorage.setItem('dsb_op_token_v1', tok);
      else localStorage.removeItem('dsb_op_token_v1');
    } catch (e) {}
  }

  // Indikator loading tipis di bagian atas layar (muncul hanya jika > 90ms)
  var Muat = {
    n: 0, tm: null,
    mulai: function () {
      this.n++;
      if (this.n === 1) {
        clearTimeout(this.tm);
        this.tm = setTimeout(function () {
          var b = document.getElementById('turbo-bar');
          if (b) b.classList.add('on');
        }, 90);
      }
    },
    selesai: function () {
      this.n = Math.max(0, this.n - 1);
      if (this.n === 0) {
        clearTimeout(this.tm);
        var b = document.getElementById('turbo-bar');
        if (b) b.classList.remove('on');
      }
    }
  };

  var API = {
    token: getStoredToken(),
    putus: false,
    lastMs: 0,
    versiServer: '',
    isConfigured: function () { return !!getGasUrl(); },
    panggil: function (action, payload, o) {
      o = o || {};
      var url = getGasUrl();
      if (!url) {
        return Promise.reject(new ApiError('NOT_CONFIGURED', 'URL backend GAS belum diisi di js/config.js.'));
      }
      var self = this;
      var tok = o.token !== undefined ? o.token : (this.token || getStoredToken());
      var req = { action: action, token: tok, payload: payload || {} };
      if (o.sesudah) req.payload._sesudah = o.sesudah;
      if (!o.diam) Muat.mulai();

      return this._kirim(url, req, o, 0).then(function (res) {
        if (!o.diam) Muat.selesai();
        if (res.tokenBaru) {
          self.token = res.tokenBaru;
          saveStoredToken(res.tokenBaru);
        }
        if (res.ms != null) self.lastMs = res.ms;
        if (res.v) self.versiServer = res.v;
        if (!BACA[action] && action !== 'batch' && res.ok) {
          Data.setelahTulis(o.sesudah, res.sesudah);
        }
        return o.lengkap ? res : res;
      }, function (err) {
        if (!o.diam) Muat.selesai();
        throw err instanceof ApiError ? err : new ApiError('JARINGAN', (err && err.message) || 'Koneksi gagal.');
      });
    },
    _kirim: function (url, req, o, coba) {
      var self = this;
      var ctrl = root.AbortController ? new AbortController() : null;
      var batas = setTimeout(function () { if (ctrl) ctrl.abort(); }, o.batasMs || 45000);
      var bolehUlang = BACA[req.action] || req.action === 'batch';
      return fetch(url, {
        method: 'POST',
        headers: { 'Content-Type': 'text/plain;charset=utf-8' }, // simple request: bebas CORS preflight
        body: JSON.stringify(req),
        redirect: 'follow',
        signal: ctrl ? ctrl.signal : undefined
      }).then(function (r) {
        clearTimeout(batas);
        if (!r.ok) throw new Error('HTTP ' + r.status);
        return r.text();
      }).then(function (t) {
        try { return JSON.parse(t); }
        catch (e) { throw new Error('Respons server bukan JSON. Pastikan URL /exec dan akses "Siapa saja".'); }
      }).then(function (res) {
        self.putus = false;
        if (!res.ok && res.error && res.error.code === 'SERVER_BUSY' && coba < 2) {
          return jeda(700 * (coba + 1)).then(function () { return self._kirim(url, req, o, coba + 1); });
        }
        return res;
      }, function (err) {
        clearTimeout(batas);
        if (bolehUlang && coba < 2) {
          return jeda(600 * (coba + 1)).then(function () { return self._kirim(url, req, o, coba + 1); });
        }
        self.putus = true;
        throw new ApiError(
          'JARINGAN',
          err && err.name === 'AbortError'
            ? 'Server tidak merespons (batas waktu). Coba lagi.'
            : 'Tidak dapat terhubung ke server GAS.'
        );
      });
    },
    hangatkan: function (lingkup) {
      var url = getGasUrl();
      if (!url) return;
      try {
        var k = 'warm_' + (lingkup || 'boot');
        var t = Number(sessionStorage.getItem(k) || 0);
        if (Date.now() - t < 240000) return;
        sessionStorage.setItem(k, String(Date.now()));
        fetch(url + '?w=' + encodeURIComponent(lingkup || 'boot'), { mode: 'no-cors' }).catch(function () {});
      } catch (e) {}
    }
  };

  var Data = {
    c: {},
    inflight: {},
    epoch: 0,
    antre: null,
    SEGAR: 30000,
    kunci: function (a, p) { return a + '|' + JSON.stringify(p || {}); },
    ambil: function (a, p, o) {
      o = o || {};
      var k = this.kunci(a, p);
      var e = this.c[k];
      var segar = o.ttl == null ? this.SEGAR : o.ttl;
      if (e && !o.paksa && !e.tulis) {
        if (e.basi || (Date.now() - e.t > segar)) {
          this._jaringan(a, p, k, true, o.onRevalidate);
        }
        return Promise.resolve(e.d);
      }
      return this._jaringan(a, p, k, false, null);
    },
    _jaringan: function (a, p, k, latar, onRevalidate) {
      var self = this;
      var ep = this.epoch;
      if (this.inflight[k]) return this.inflight[k];
      var pr = this._antre(a, p, latar).then(function (res) {
        delete self.inflight[k];
        if (ep !== self.epoch && latar) return res;
        var lama = self.c[k];
        var h = hashData(res);
        self.c[k] = { d: res, t: Date.now(), h: h };
        self.simpanSesi();
        if (latar && lama && lama.h !== h && typeof onRevalidate === 'function') {
          onRevalidate(res);
        }
        return res;
      }, function (er) {
        delete self.inflight[k];
        if (latar) return null;
        throw er;
      });
      this.inflight[k] = pr;
      return pr;
    },
    _antre: function (a, p, diam) {
      var self = this;
      return new Promise(function (ok, gagal) {
        if (!self.antre) {
          self.antre = [];
          setTimeout(function () { self._kirimAntre(); }, 0);
        }
        self.antre.push({ a: a, p: p, ok: ok, gagal: gagal, diam: diam });
      });
    },
    _kirimAntre: function () {
      var q = this.antre;
      this.antre = null;
      while (q && q.length) {
        var paket = q.splice(0, 10);
        if (paket.length === 1) {
          var j = paket[0];
          API.panggil(j.a, j.p, { diam: j.diam }).then(j.ok, j.gagal);
          continue;
        }
        (function (paket) {
          API.panggil(
            'batch',
            { calls: paket.map(function (x) { return { action: x.a, payload: x.p }; }) },
            { diam: paket.every(function (x) { return x.diam; }) }
          ).then(function (res) {
            var hasil = (res && res.data) || [];
            paket.forEach(function (x, i) {
              var r = hasil[i] || { ok: false, success: false, message: 'Batch kosong' };
              if (r.tokenBaru) {
                API.token = r.tokenBaru;
                saveStoredToken(r.tokenBaru);
              }
              x.ok(r);
            });
          }, function (er) {
            paket.forEach(function (x) { x.gagal(er); });
          });
        })(paket);
      }
    },
    setelahTulis: function (minta, hasil) {
      this.epoch++;
      var c = this.c, self = this;
      Object.keys(c).forEach(function (k) { c[k].basi = true; c[k].tulis = true; });
      (hasil || []).forEach(function (r, i) {
        var q = minta && minta[i];
        if (r && r.ok && q) {
          self.c[self.kunci(q[0], q[1])] = { d: r, t: Date.now(), h: hashData(r) };
        }
      });
    },
    hapusSemua: function () {
      this.c = {};
      this.inflight = {};
      this.epoch++;
      try { sessionStorage.removeItem('swr_dash_v2'); } catch (e) {}
    },
    simpanSesi: debounce(function () {
      try {
        var o = {};
        Object.keys(Data.c)
          .sort(function (a, b) { return Data.c[b].t - Data.c[a].t; })
          .slice(0, 20)
          .forEach(function (k) { o[k] = Data.c[k]; });
        sessionStorage.setItem('swr_dash_v2', JSON.stringify(o));
      } catch (e) {}
    }, 800),
    pulihkanSesi: function () {
      try {
        var o = JSON.parse(sessionStorage.getItem('swr_dash_v2') || '{}');
        Object.keys(o).forEach(function (k) {
          o[k].basi = true;
          Data.c[k] = o[k];
        });
      } catch (e) {}
    }
  };

  function Q(a, p, o) { return Data.ambil(a, p, o); }
  function T(a, p, o) { return API.panggil(a, p, o); }

  // Pulihkan cache SWR segera saat script dimuat agar F5 0ms menunggu
  Data.pulihkanSesi();
  API.hangatkan('boot');

  // Bridge kompatibel google.script.run -> REST API (batch & SWR otomatis)
  function createGasRunner() {
    var succ = null, fail = null;
    var runner = {
      withSuccessHandler: function (fn) { succ = fn; return runner; },
      withFailureHandler: function (fn) { fail = fn; return runner; }
    };

    function callRead(action, payload, opts) {
      Q(action, payload, opts).then(function (res) {
        if (succ) succ(res);
      }, function (err) {
        if (fail) fail(err);
      });
    }

    function callWrite(action, payload, tok) {
      T(action, payload, { token: tok }).then(function (res) {
        if (succ) succ(res);
      }, function (err) {
        if (fail) fail(err);
      });
    }

    runner.getInitialServerData = function (token, clientSig) {
      callRead('initial.get', { clientSig: clientSig || '' }, { token: token });
    };
    runner.getShat3Fisik = function () { callRead('shat3.get', {}); };
    runner.getAdkDatasets = function () { callRead('adk.get', {}); };
    runner.getMonthlyRealisasi = function () { callRead('monthly.get', {}); };
    runner.getPnbp = function () { callRead('pnbp.get', {}); };
    runner.compareUploadHistory = function (targetId, prevId) {
      callRead('history.compare', { targetId: targetId, prevId: prevId });
    };
    runner.getPaparanBaseline = function (uploadId, satCode) {
      callRead('paparan.baseline', { uploadId: uploadId, satCode: satCode });
    };

    runner.loginOperator = function (kodeInput) {
      T('auth.login', { kode: kodeInput }, { token: '' }).then(function (res) {
        if (res && res.success && res.data && res.data.token) {
          API.token = res.data.token;
          saveStoredToken(res.data.token);
        }
        if (succ) succ(res);
      }, function (err) { if (fail) fail(err); });
    };
    runner.changeOperatorCode = function (currentCode, newCode, token) {
      T('auth.changeCode', { currentCode: currentCode, newCode: newCode }, { token: token }).then(function (res) {
        if (res && res.success && res.data && res.data.token) {
          API.token = res.data.token;
          saveStoredToken(res.data.token);
        }
        if (succ) succ(res);
      }, function (err) { if (fail) fail(err); });
    };
    runner.logoutAllOperators = function (token) {
      T('auth.logoutAll', {}, { token: token }).then(function (res) {
        API.token = '';
        saveStoredToken('');
        Data.hapusSemua();
        if (succ) succ(res);
      }, function (err) { if (fail) fail(err); });
    };

    runner.saveUploadedDataset = function (payload, token) { callWrite('dataset.save', payload, token); };
    runner.saveSp2dRawFile = function (uploadId, fileName, base64Data, mimeType, token) {
      callWrite('sp2d.saveRaw', { uploadId: uploadId, fileName: fileName, base64Data: base64Data, mimeType: mimeType }, token);
    };
    runner.activateHistoryDataset = function (uploadId, token) { callWrite('history.activate', { uploadId: uploadId }, token); };
    runner.restoreDefaultDataset = function (token, baseRekap) { callWrite('dataset.restore', { baseRekap: baseRekap }, token); };
    runner.saveAdkBatch = function (list, token) { callWrite('adk.saveBatch', { list: list }, token); };
    runner.saveShat3Fisik = function (payload, token) { callWrite('shat3.save', payload, token); };
    runner.saveMonthlyRealisasi = function (payload, token) { callWrite('monthly.save', payload, token); };
    runner.savePnbp = function (payload, token) { callWrite('pnbp.save', payload, token); };

    return runner;
  }

  root.API = API;
  root.Data = Data;
  root.Q = Q;
  root.T = T;
  root.ApiError = ApiError;
  root.GAS_BRIDGE = {
    isConfigured: function () { return !!getGasUrl(); },
    run: createGasRunner
  };
})(window);
