// ZeraSalon PWA Installer — Hỗ trợ cài App 1 chạm trên Android & hướng dẫn trực quan trên iPhone/iPad
(function () {
  'use strict';

  let deferredPrompt = null;

  const isStandalone = () =>
    window.matchMedia('(display-mode: standalone)').matches ||
    window.navigator.standalone === true;

  const isIOS = () =>
    /iPad|iPhone|iPod/.test(navigator.userAgent) ||
    (navigator.platform === 'MacIntel' && navigator.maxTouchPoints > 1);

  // Đăng ký Service Worker siêu nhẹ
  if ('serviceWorker' in navigator && location.protocol === 'https:') {
    window.addEventListener('load', () => {
      navigator.serviceWorker.register('/sw.js').catch(() => {});
    });
  }

  function updateInstallButtons() {
    const installed = isStandalone();
    document.querySelectorAll('[data-pwa-install]').forEach((btn) => {
      btn.style.display = installed ? 'none' : '';
    });
  }

  window.addEventListener('beforeinstallprompt', (e) => {
    e.preventDefault();
    deferredPrompt = e;
    updateInstallButtons();
  });

  window.addEventListener('appinstalled', () => {
    deferredPrompt = null;
    updateInstallButtons();
  });

  function showGuideModal(iosMode) {
    const existing = document.getElementById('zera-pwa-guide');
    if (existing) existing.remove();

    const wrap = document.createElement('div');
    wrap.id = 'zera-pwa-guide';
    wrap.style.cssText =
      'position:fixed;inset:0;z-index:9999;background:rgba(10,28,20,0.68);display:flex;align-items:flex-end;justify-content:center;padding:14px;';

    const stepsHTML = iosMode
      ? `<div style="display:flex;flex-direction:column;gap:10px;margin:14px 0;font-size:14px;color:#1b2c24">
          <div style="background:#f3f9f6;border:1px solid #d5e8de;border-radius:12px;padding:11px 13px">
            <strong>Bước 1:</strong> Bấm nút <strong>Chia sẻ (⬆)</strong> ở thanh dưới cùng của trình duyệt Safari.
          </div>
          <div style="background:#f3f9f6;border:1px solid #d5e8de;border-radius:12px;padding:11px 13px">
            <strong>Bước 2:</strong> Cuộn xuống chọn <strong>"Thêm vào MH chính" (Add to Home Screen)</strong> → bấm <strong>Thêm</strong>.
          </div>
        </div>`
      : `<div style="display:flex;flex-direction:column;gap:10px;margin:14px 0;font-size:14px;color:#1b2c24">
          <div style="background:#f3f9f6;border:1px solid #d5e8de;border-radius:12px;padding:11px 13px">
            <strong>Bước 1:</strong> Bấm dấu <strong>⋮ (3 chấm)</strong> ở góc trên bên phải trình duyệt Chrome.
          </div>
          <div style="background:#f3f9f6;border:1px solid #d5e8de;border-radius:12px;padding:11px 13px">
            <strong>Bước 2:</strong> Chọn <strong>"Cài đặt ứng dụng"</strong> hoặc <strong>"Thêm vào màn hình chính"</strong> → bấm <strong>Cài đặt</strong>.
          </div>
        </div>`;

    wrap.innerHTML = `
      <div style="background:#fff;border-radius:18px;max-width:420px;width:100%;padding:20px;box-shadow:0 16px 40px rgba(0,0,0,0.25);font-family:'Be Vietnam Pro',system-ui,sans-serif">
        <div style="display:flex;align-items:center;gap:12px;margin-bottom:6px">
          <img src="logo.svg" alt="ZeraSalon" style="width:42px;height:42px;border-radius:11px" />
          <div style="flex:1">
            <div style="font-weight:700;font-size:16px;color:#10261d">Cài ZeraSalon về điện thoại</div>
            <div style="font-size:12.5px;color:#556b60">Mở toàn màn hình, siêu nhẹ, chạy mượt mọi máy</div>
          </div>
        </div>
        ${stepsHTML}
        <button type="button" id="zera-pwa-close" style="width:100%;height:44px;border:0;border-radius:11px;background:#1b7f56;color:#fff;font-weight:700;font-size:14.5px;cursor:pointer">
          Đã hiểu
        </button>
      </div>
    `;

    document.body.appendChild(wrap);
    wrap.querySelector('#zera-pwa-close').addEventListener('click', () => wrap.remove());
    wrap.addEventListener('click', (e) => {
      if (e.target === wrap) wrap.remove();
    });
  }

  async function triggerInstall() {
    if (isStandalone()) return;
    if (deferredPrompt) {
      deferredPrompt.prompt();
      try {
        await deferredPrompt.userChoice;
      } catch (_) {}
      deferredPrompt = null;
      updateInstallButtons();
      return;
    }
    showGuideModal(isIOS());
  }

  document.addEventListener('click', (e) => {
    const btn = e.target.closest('[data-pwa-install]');
    if (btn) {
      e.preventDefault();
      triggerInstall();
    }
  });

  document.addEventListener('DOMContentLoaded', updateInstallButtons);
  window.ZeraPWA = { triggerInstall, isStandalone, isIOS };
})();
