/* ตัวปลดล็อกร่วมของ Calendar for Staff และ Dashboard
   ใส่รหัสครั้งเดียวเข้าได้ทั้งสองหน้า และข้ามแท็บได้ด้วย

   เก็บใน localStorage พร้อมเวลาหมดอายุ (12 ชม.) เพื่อไม่ให้ค้างปลดล็อก
   ข้ามวันบนเครื่องที่ใช้ร่วมกัน  */
window.LNGLock = (function () {
  var HASH = '75714cdbe526855e8bf859eec9cdb3210daac6f51da12f142a169152030d975a';
  var KEY = 'lng-unlock';
  var TTL = 12 * 60 * 60 * 1000;

  function sha256(s) {
    return crypto.subtle.digest('SHA-256', new TextEncoder().encode(s))
      .then(function (b) {
        return [].map.call(new Uint8Array(b), function (x) {
          return x.toString(16).padStart(2, '0');
        }).join('');
      });
  }

  function isUnlocked() {
    try {
      var until = parseInt(localStorage.getItem(KEY) || '0', 10);
      if (until && Date.now() < until) return true;
      if (until) localStorage.removeItem(KEY);        // หมดอายุแล้ว
    } catch (e) {}
    return false;
  }

  function remember() {
    try { localStorage.setItem(KEY, String(Date.now() + TTL)); } catch (e) {}
  }

  function lock() {
    try { localStorage.removeItem(KEY); } catch (e) {}
  }

  /* คืน Promise<boolean> — true เมื่อรหัสถูกและบันทึกการปลดล็อกแล้ว */
  function tryPassword(pw) {
    return sha256(pw).then(function (h) {
      if (h !== HASH) return false;
      remember();
      return true;
    });
  }

  return { isUnlocked: isUnlocked, tryPassword: tryPassword, lock: lock };
})();
