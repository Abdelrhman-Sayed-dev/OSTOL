(() => {
  if ('serviceWorker' in navigator) addEventListener('load', () => navigator.serviceWorker.register('/sw.js'));
  const add = (tag, css, text) => { const el = document.createElement(tag); el.style.cssText = css; el.textContent = text || ''; document.body.appendChild(el); return el; };

  // زر التثبيت
  let prompt, btn;
  addEventListener('beforeinstallprompt', e => {
    e.preventDefault(); prompt = e;
    if (btn) return;
    btn = add('button', 'position:fixed;bottom:16px;left:16px;z-index:99999;padding:12px 18px;border:0;border-radius:24px;background:#1a6b58;color:#fff;font:inherit', 'تثبيت التطبيق');
    btn.onclick = async () => { btn.remove(); btn = null; prompt.prompt(); };
  });
  addEventListener('appinstalled', () => btn && btn.remove());

  // تنبيه انقطاع الاتصال
  let bar;
  const net = () => {
    if (!navigator.onLine && !bar) bar = add('div', 'position:fixed;top:0;left:0;right:0;z-index:100000;padding:8px;background:#b91c1c;color:#fff;text-align:center', 'غير متصل — البيانات المعروضة قد تكون قديمة ولن يتم حفظ أي تغيير');
    else if (navigator.onLine && bar) { bar.remove(); bar = null; }
  };
  addEventListener('online', net); addEventListener('offline', net); addEventListener('load', net);

  // تأخير إلغاء رابط الـ Blob حتى لا ينقطع التنزيل على الموبايل
  const revoke = URL.revokeObjectURL.bind(URL);
  URL.revokeObjectURL = u => setTimeout(() => revoke(u), 60000);

  // داخل التطبيق المثبّت: تقارير الطباعة تُعرض في إطار بدل نافذة منبثقة
  const open = window.open.bind(window);
  window.open = (url, ...rest) => {
    if (url || !matchMedia('(display-mode: standalone)').matches) return open(url, ...rest);
    const box = add('div', 'position:fixed;inset:0;z-index:100001;background:#fff;display:flex;flex-direction:column');
    const x = document.createElement('button'); x.textContent = 'إغلاق'; x.style.cssText = 'padding:12px';
    const f = document.createElement('iframe'); f.style.cssText = 'flex:1;border:0';
    box.append(x, f); x.onclick = () => box.remove();
    f.contentWindow.close = x.onclick;
    return f.contentWindow;
  };
})();
