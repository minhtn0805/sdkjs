/* SPDX-License-Identifier: AGPL-3.0-only */
/*
 * Lõi bộ gõ tiếng Việt (Telex, VNI), Unicode dựng sẵn (NFC).
 * Viết mới, không dùng lại mã của UniKey hay bộ gõ khác. Không phụ thuộc DOM hay ONLYOFFICE.
 *
 * Mỗi lần gọi trả về { handled, backspaces, insert }. Nơi gọi xóa `backspaces` ký tự trước con trỏ,
 * chèn `insert`, rồi chặn phím nếu handled = true, hoặc để phím chạy tiếp như thường nếu false.
 * Thường chỉ cần gọi key(event); input() và backspace() là hai hàm bên dưới nó.
 */
(function (root, factory) {
  if (typeof module === 'object' && module.exports) module.exports = factory();
  else {
    root['AscCommon'] = root['AscCommon'] || {};
    root['AscCommon'].VietInput = factory();
  }
})(typeof window !== 'undefined' ? window : this, function () {
  'use strict';

  const BASE = { 'ă': 'a', 'â': 'a', 'ê': 'e', 'ô': 'o', 'ơ': 'o', 'ư': 'u', 'đ': 'd' };
  const HAT = { a: 'â', e: 'ê', o: 'ô' };
  const TONES = ['', '\u0301', '\u0300', '\u0309', '\u0303', '\u0323']; // ngang sắc huyền hỏi ngã nặng
  const TELEX_TONE = { z: 0, s: 1, f: 2, r: 3, x: 4, j: 5 };
  const isVowel = c => 'aăâeêioôơuưy'.includes(c);
  const baseOf = c => BASE[c] || c;

  const ONSETS = new Set(('b c ch d đ g gh gi h k kh kr l m n ng ngh nh p ph qu r s t th tr v x').split(' ').concat(''));
  const RIMES = new Set((
    'a ac ach ai am an ang anh ao ap at au ay ăc ăk ăm ăn ăng ăp ăt âc âm ân âng âp ât âu ây ' +
    'e ec em en eng eo ep et ê êch êm ên ênh êp êt êu ' +
    'i ia ich im in inh ip it iu iêc iêm iên iêng iêp iêt iêu y ych ynh yt yu yêm yên yêng yêt yêu ' +
    'o oa oac oach oai oam oan oang oanh oao oap oat oay oăc oăm oăn oăng oăp oăt oc oe oem oen oeo oet oi om on ong ' +
    'ooc oong oot op ot ô ôc ôi ôm ôn ông ôp ôt ơ ơi ơm ơn ơp ơt ' +
    'u ua uân uâng uât uây uc uê uêch uênh uêu ui um un ung uôc uôi uôm uôn uông uôt uơ up ut ' +
    'uy uya uych uyn uynh uyp uyt uyu uyên uyêt ư ưa ưc ưi ưm ưn ưng ưt ưu ươ ươc ươi ươm ươn ương ươp ươt ươu').split(' '));

  // Mọi đoạn đầu của vần, kể cả khi chưa bỏ dấu mũ/móc/trăng ("tuong" là đoạn đầu hợp lệ của "tương").
  const RIME_PREFIX = new Set();
  const addPrefixes = (rime, i, acc) => {
    RIME_PREFIX.add(acc);
    if (i === rime.length) return;
    addPrefixes(rime, i + 1, acc + rime[i]);
    if (BASE[rime[i]]) addPrefixes(rime, i + 1, acc + BASE[rime[i]]);
  };
  RIMES.forEach(r => addPrefixes(r, 0, ''));
  const ONSET_PREFIX = new Set(['q']);
  ONSETS.forEach(o => { for (let i = 0; i <= o.length; i++) ONSET_PREFIX.add(o.slice(0, i)); });

  /** Tách âm đầu và vần. `ok`: có thể còn gõ tiếp thành âm tiết đúng; `full`: đã là âm tiết đúng. */
  function parse(s) {
    let n = 0;
    while (n < s.length && !isVowel(s[n])) n++;
    if (n === s.length) return { start: n, rime: '', ok: ONSET_PREFIX.has(s), full: false };
    const at = k => {
      const rime = s.slice(k), on = ONSETS.has(s.slice(0, k));
      return { start: k, rime, ok: on && RIME_PREFIX.has(rime), full: on && RIMES.has(rime) };
    };
    if (s.startsWith('qu') && n === 1) return at(2);
    if (s.startsWith('gi') && s.length > 2) {
      const a = at(3 - 1), b = at(1);
      if (isVowel(s[2]) && (a.full || (a.ok && !b.full))) return a;
      return b;
    }
    return at(n);
  }

  const badTone = (rime, tone) => tone >= 2 && tone <= 4 && /(c|ch|k|p|t)$/.test(rime);

  /** Vị trí đặt dấu thanh trong vần. */
  function toneIndex(rime, modern) {
    let n = 0;
    while (n < rime.length && isVowel(rime[n])) n++;
    for (let i = n - 1; i >= 0; i--) if (BASE[rime[i]]) return i;
    if (n <= 1) return 0;
    if (n < rime.length) return n - 1;
    if (n >= 3) return 1;
    const v = rime.slice(0, 2);
    if (v === 'oa' || v === 'oe' || v === 'uy') return modern ? 1 : 0;
    return (v === 'ie' || v === 'ye' || v === 'ue' || v === 'uo') ? 1 : 0;
  }

  const PASS = () => ({ handled: false, backspaces: 0, insert: '' });
  const isWide = ch => ch.charCodeAt(0) > 0x7f && /[\p{L}\p{M}]/u.test(ch);

  class VietInput {
    /**
     * method: 'telex' | 'vni'
     * toneStyle: 'old' (hòa, thúy) | 'modern' (hoà, thuý)
     * spellCheck: chỉ bỏ dấu khi còn có thể thành âm tiết tiếng Việt; từ sai thì trả lại phím đã gõ
     * onSuspend(reason): báo nơi gọi khi lõi tự tạm ngưng vì thấy bộ gõ khác
     */
    constructor(options) {
      this.options = Object.assign(
        { enabled: true, method: 'telex', toneStyle: 'old', spellCheck: true, onSuspend: null }, options);
      this.suspended = false;
      this.reset();
    }

    get active() { return this.options.enabled && !this.suspended; }

    /** Bật/tắt bằng tay. Bật lại cũng là cách thoát trạng thái tạm ngưng. */
    setEnabled(on) { this.options.enabled = !!on; this.suspended = false; this.reset(); }
    setMethod(method) {
      if (method !== 'telex' && method !== 'vni') throw new Error('Kiểu gõ không hỗ trợ: ' + method);
      this.options.method = method; this.reset();
    }

    /** Gọi khi con trỏ nhảy chỗ khác, mất tiêu điểm, bôi chọn, dán, hoàn tác... */
    reset() {
      this.letters = [];   // { c: chữ thường đã có mũ/móc nhưng chưa có thanh, up, w }
      this.tone = 0;
      this.raw = [];       // phím gốc
      this.off = {};       // nhóm phím đã bị người dùng hủy bằng cách gõ lặp
      this.literal = false;
      this.keepAsIs = false; // đã hủy dấu hoặc đã xóa lùi: không trả lại phím gốc nữa
      this.saved = null;
      this.triple = false; // vừa gõ "ddd" trong chữ viết tắt (HDD, hoặc đang gõ tiếp GDĐT)
    }

    get word() { return this._render(); }

    /** Nạp từ có sẵn ngay trước con trỏ để sửa dấu. Trả về false nếu không phải một từ. */
    load(text) {
      this.reset();
      const letters = [];
      let tone = 0;
      for (const ch of text.normalize('NFC')) {
        const marks = ch.normalize('NFD');
        const t = TONES.findIndex((m, i) => i > 0 && marks.includes(m));
        const plain = (t > 0 ? marks.replace(TONES[t], '') : marks).normalize('NFC');
        const c = plain.toLowerCase();
        if (!/^[a-zăâêôơưđ]$/.test(c) || (t > 0 && tone)) return false;
        if (t > 0) tone = t;
        letters.push({ c, up: plain !== c });
      }
      this.letters = letters; this.tone = tone;
      this.raw = Array.from(text); this.keepAsIs = true;
      return letters.length > 0;
    }

    /**
     * Điểm vào chính: nhận sự kiện keydown (hoặc đối tượng có cùng trường).
     * Mọi tổ hợp có Ctrl, Alt (kể cả AltGr) hay phím Windows đi qua nguyên vẹn.
     */
    key(e) {
      const k = e.key;
      if (k === 'Shift' || k === 'Control' || k === 'Alt' || k === 'AltGraph' || k === 'Meta' || k === 'CapsLock') return PASS();
      if (e.ctrlKey || e.altKey || e.metaKey || (e.getModifierState && e.getModifierState('AltGraph'))) {
        this.reset();
        return PASS();
      }
      if (e.isComposing || e.keyCode === 229) { this.reset(); return PASS(); } // bộ gõ hệ thống đang soạn
      if (k === 'Backspace') return this.backspace();
      if (k === 'Enter' || k === 'Tab') {
        if (!this.active) return PASS();
        return this._boundary();
      }
      if (typeof k !== 'string' || Array.from(k).length !== 1) { this.reset(); return PASS(); }
      return this.input(k, e.keyCode === 231); // 231 = VK_PACKET, chữ do chương trình khác gửi
    }

    /** Một ký tự sắp được chèn từ bàn phím. `injected`: phím do chương trình khác gửi vào. */
    input(ch, injected) {
      if (!this.active) return PASS();
      if (injected || isWide(ch)) {
        if (isWide(ch)) this.noticeExternal(ch); else this.reset();
        return PASS();
      }
      const before = this._render();
      const key = ch.toLowerCase();
      const isLetter = ch.length === 1 && key >= 'a' && key <= 'z';
      const isDigit = this.options.method === 'vni' && ch.length === 1 && ch >= '0' && ch <= '9';
      if (!isLetter && !isDigit) return this._boundary();

      if (isDigit) {
        if (this.literal || !this._vni(key)) return this._boundary();
        if (this.undone) {  // "a11" -> "a1", chữ số khép từ lại
          this.undone = false;
          const edit = this._diff(before, this._render() + ch, ch);
          this.reset();
          return edit;
        }
        this.raw.push(ch);
      } else {
        const snap = this._snapshot();
        this.raw.push(ch);
        if (this.literal || this.options.method === 'vni' || !this._telex(key, ch)) this._append(ch, snap);
      }
      return this._diff(before, this._render(), ch);
    }

    /** Phím xóa lùi: xóa đúng một ký tự đang thấy, dấu thanh tự về chỗ đúng. */
    backspace() {
      if (!this.active || !this.letters.length) { this.reset(); return PASS(); }
      const before = this._render();
      this.triple = false;
      if (this.saved && this.letters.length === this.saved.length) {
        // Chữ vừa xóa chính là chữ làm từ bị trả về phím gốc: lấy lại từ có dấu.
        Object.assign(this, this.saved.state);
        this.saved = null;
      } else {
        const last = this.letters.length - 1;
        if (this.tone && this._tonePos() === last) this.tone = 0;
        this.letters.pop();
        if (!this.letters.some(l => isVowel(l.c))) this.tone = 0;
        this.off = {};
        if (this.literal) this.raw.pop();
        else if (this.tone || this.letters.some(l => BASE[l.c])) this.keepAsIs = true;
        else {
          this.raw = this.letters.map(l => l.up ? l.c.toUpperCase() : l.c);
          this.keepAsIs = false;
        }
      }
      if (!this.letters.length) this.reset();
      const after = this._render();
      if (after === before.slice(0, -1)) return PASS();
      return this._diff(before, after, null);
    }

    /** Gọi khi thấy chữ tiếng Việt đến từ nguồn khác (UniKey, EVKey, bộ gõ Windows). */
    noticeExternal(text) {
      if (!this.active || !Array.from(text).some(isWide)) { this.reset(); return false; }
      this.reset();
      this.suspended = true;
      if (this.options.onSuspend) this.options.onSuspend('external-ime');
      return true;
    }

    // ---------- nội bộ ----------

    _str() { return this.letters.map(l => l.c).join(''); }

    _tonePos() {
      const p = parse(this._str());
      return p.rime ? p.start + toneIndex(p.rime, this.options.toneStyle === 'modern') : -1;
    }

    _render() {
      const pos = this.tone ? this._tonePos() : -1;
      return this.letters.map((l, i) => {
        const c = i === pos ? (l.c + TONES[this.tone]).normalize('NFC') : l.c;
        return l.up ? c.toUpperCase() : c;
      }).join('');
    }

    _diff(before, after, ch) {
      if (ch !== null && after === before + ch) return PASS();
      let n = 0;
      while (n < before.length && n < after.length && before[n] === after[n]) n++;
      return { handled: true, backspaces: before.length - n, insert: after.slice(n) };
    }

    _snapshot() {
      return {
        letters: this.letters.map(l => Object.assign({}, l)), tone: this.tone, raw: this.raw.slice(),
        off: Object.assign({}, this.off), literal: this.literal, keepAsIs: this.keepAsIs
      };
    }

    /** Chữ viết tắt có Đ không đứng đầu (NĐ, QĐ, HĐND): không phải âm tiết nên không xét chính tả. */
    _abbr() { return this.letters.some((l, i) => i > 0 && l.c === 'đ'); }

    _marked() { return this.tone > 0 || this.letters.some(l => BASE[l.c]); }

    _boundary() {
      const before = this._render();
      if (this.options.spellCheck && !this.literal && !this.keepAsIs && this._marked() && !this._abbr()) {
        const p = parse(this._str());
        if (p.rime && !p.full) this._revert();
      }
      const edit = this._diff(before, this._render(), null);
      edit.handled = false; // dấu cách, Enter... vẫn do trình soạn thảo xử lý (tự sửa, xuống dòng)
      this.reset();
      return edit;
    }

    /** Trả từ về phím gốc; riêng "dd"/"d9" ở đầu vẫn là đ vì không nhầm với tiếng Anh (ĐHSPA). */
    _revert() {
      const head = this.raw.slice(0, 2).join('').toLowerCase();
      const keys = this.raw.slice();
      const dd = head === 'dd' || head === 'd9';
      if (dd) keys.splice(1, 1);
      this.letters = keys.map(k => ({ c: k.toLowerCase(), up: k !== k.toLowerCase() }));
      if (dd) this.letters[0].c = 'đ';
      this.raw = this.letters.map(l => l.up ? l.c.toUpperCase() : l.c);
      this.tone = 0;
      this.literal = true;
    }

    _append(ch, snap) {
      const c = ch.toLowerCase();
      // "ddd" rồi gõ tiếp phụ âm: chữ d giữ nguyên đứng trước đ (GDDDT ra GDĐT); gõ xong ở đó thì là HDD.
      if (this.triple && c !== 'd' && !isVowel(c)) {
        this.letters[this.letters.length - 1].c = 'đ';
        this.off.d = false;
      }
      this.triple = false;
      this.letters.push({ c, up: ch !== c });
      if (this.literal) return;
      let p = parse(this._str());
      // "uơ"/"ưo" có chữ theo sau thì là "ươ": thuở nhưng thương.
      if (/^(uơ|ưo)./.test(p.rime) && RIME_PREFIX.has('ươ' + p.rime.slice(2))) {
        this.letters[p.start].c = 'ư'; this.letters[p.start + 1].c = 'ơ';
        p = parse(this._str());
      }
      if (this.options.spellCheck && !this.keepAsIs && p.rime && this._marked() && !this._abbr() &&
          (!p.ok || badTone(p.rime, this.tone))) {
        this._revert();
        this.saved = { length: this.letters.length, state: snap };
      }
    }

    /** Thử lần lượt các phương án đổi chữ; phương án ra âm tiết hợp lệ được chọn trước. */
    _try(options) {
      const cur = this._str();
      const apply = o => o.forEach(([i, c]) => { this.letters[i].c = c; });
      const result = o => { const a = Array.from(cur); o.forEach(([i, c]) => { a[i] = c; }); return a.join(''); };
      const usable = options.filter(o => result(o) !== cur);
      const pick = usable.find(o => {
        const p = parse(result(o));
        return p.ok && !badTone(p.rime, this.tone);
      }) || (this.options.spellCheck ? null : usable[0]);
      if (!pick) return false;
      apply(pick);
      return true;
    }

    _undo(group, marks, key) {
      if (!this.letters.some(l => marks.includes(l.c))) return false;
      const last = this.letters[this.letters.length - 1];
      if (key === 'w' && last.w) this.letters.pop();
      this.letters.forEach(l => { if (marks.includes(l.c)) l.c = BASE[l.c]; });
      return this._undone(group);
    }

    _undone(group) {
      this.off[group] = true; this.keepAsIs = true; this.undone = true;
      return true;
    }

    _hat(base) {
      const o = [];
      for (let i = this.letters.length - 1; i >= 0; i--) {
        const b = baseOf(this.letters[i].c);
        if (HAT[b] && (!base || b === base)) o.push([[i, HAT[b]]]);
      }
      return this._try(o);
    }

    _horn(withBreve, onlyBreve) {
      const s = this._str(), p = parse(s), o = [];
      const each = (b, to) => {
        for (let i = p.start; i < s.length; i++) if (baseOf(s[i]) === b) o.push([[i, to]]);
      };
      if (!onlyBreve) {
        const k = p.start;
        if (/^[uư][oôơ]/.test(p.rime)) {
          if (p.rime.length > 2 || p.rime[0] === 'ư') o.push([[k, 'ư'], [k + 1, 'ơ']]);
          else o.push([[k + 1, 'ơ']]);
        }
        each('u', 'ư'); each('o', 'ơ');
      }
      if (withBreve || onlyBreve) each('a', 'ă');
      // Đã có dấu của chính nhóm này thì lần gõ nữa là hủy, trừ khi còn "ưo" cần thêm móc cho o.
      const own = onlyBreve ? 'ă' : withBreve ? 'ăơư' : 'ơư';
      if (Array.from(s).some(c => own.includes(c)) && !/^ư[oô]/.test(p.rime)) return false;
      return this._try(o);
    }

    /**
     * Chữ viết tắt: "dd" liền nhau sau một phụ âm (NDD, HDDND, HDDLDD). Từ tiếng Anh chỉ có "dd" sau nguyên âm
     * (add, middle) nên không bị đụng tới. Gõ thêm một phím nữa để hủy.
     */
    _ddInside(group, up) {
      const n = this.letters.length - 1;
      if (n < 1) return false;
      const last = this.letters[n];
      if (last.c === 'đ') {
        last.c = 'd';
        // Đã có đ phía trước (ĐTDĐ) thì "ddd" là d rồi đ, không phải hủy.
        if (group === 'd' && this.letters[n - 1].c !== 'd' && this.letters.some(l => l.c === 'đ')) {
          this.letters.push({ c: 'đ', up: up });
          return true;
        }
        return this._undone(group);
      }
      if (last.c !== 'd' || isVowel(this.letters[n - 1].c) || this.tone ||
          this.letters.some(l => l.c !== 'đ' && BASE[l.c])) return false;
      last.c = 'đ';
      return true;
    }

    /** Hủy đ ở đầu từ. Trong chữ viết tắt (ĐTDĐ), chữ d gõ sau đó là chữ mới. */
    _undoHead(group, key) {
      if (this.letters[0].c !== 'đ') return false;
      if (group === 'd' && this.letters.length > 1 && !this.letters.some(l => isVowel(l.c))) return false;
      return this._undo(group, 'đ', key);
    }

    _dd() {
      const l = this.letters[0];
      if (!l || l.c !== 'd') return false;
      const p = parse(this._str());
      if (this.letters.length > 1 && (!p.rime || (this.options.spellCheck && !p.ok))) return false;
      l.c = 'đ';
      return true;
    }

    _toneKey(t) {
      if (t === 0) {
        if (!this.tone) return false;
        this.tone = 0;
        return true;
      }
      const p = parse(this._str());
      if (!p.rime) return false;
      if (this.tone === t) { this.tone = 0; return this._undone('tone'); }
      if (this.options.spellCheck && (!p.ok || badTone(p.rime, t))) return false;
      this.tone = t;
      return true;
    }

    /** true nếu phím đã được dùng để bỏ dấu (khi hủy dấu thì tự thêm chữ vừa gõ). */
    _telex(key, ch) {
      let used = false, group = key;
      this.undone = false;
      if (key in TELEX_TONE) {
        group = 'tone';
        used = !this.off.tone && this._toneKey(TELEX_TONE[key]);
      } else if (this.off[key]) {
        return false;
      } else if (key === 'd') {
        used = this._ddInside('d', ch !== key) || this._dd() || (this.letters.length > 0 && this._undoHead('d', key));
        this.triple = this.undone && this.letters.length > 1;
      } else if (HAT[key]) {
        used = this._hat(key) || this._undo(key, HAT[key], key);
      } else if (key === 'w') {
        used = this._horn(true, false) || this._undo('w', 'ăơư', key);
        if (!used && !this.letters.some(l => isVowel(l.c)) &&
            (!this.options.spellCheck || ONSETS.has(this._str()))) {
          this.letters.push({ c: 'ư', up: ch !== key, w: true });
          used = true;
        }
      }
      if (this.undone) {
        this.undone = false;
        this.letters.push({ c: key, up: ch !== key });
      }
      return used;
    }

    _vni(key) {
      this.undone = false;
      const d = +key;
      if (!this.letters.length) return false;
      if (d <= 5) return this._toneKey(d);
      if (d === 6) return this._hat() || this._undo('6', 'âêô', key);
      if (d === 7) return this._horn(false, false) || this._undo('7', 'ơư', key);
      if (d === 8) return this._horn(false, true) || this._undo('8', 'ă', key);
      return this._ddInside('9') || this._dd() || this._undoHead('9', key);
    }
  }

  VietInput.ONSETS = ONSETS;
  VietInput.RIMES = RIMES;
  VietInput.badTone = badTone;
  VietInput.hasWideLetter = text => Array.from(text).some(isWide);
  return VietInput;
});
