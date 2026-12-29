// ZeraSalon PWA Installer — Cài App 1 chạm cho Máy tính (Windows/Mac) & Điện thoại (Android/iPhone)
(function () {
  'use strict';

  let deferredPrompt = null;

  const isStandalone = () =>
    window.matchMedia('(display-mode: standalone)').matches ||
    window.navigator.standalone === true;

  const isIOS = () =>
    /iPad|iPhone|iPod/.test(navigator.userAgent) ||
    (navigator.platform === 'MacIntel' && navigator.maxTouchPoints > 1);

  const isMobile = () =>
    isIOS() || /Android|webOS|BlackBerry|IEMobile|Opera Mini/i.test(navigator.userAgent);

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

  function showGuideModal() {
    const existing = document.getElementById('zera-pwa-guide');
    if (existing) existing.remove();

    const ios = isIOS();
    const mobile = isMobile();
    const isStaffApp = location.pathname.includes('nhanvien');
    const appName = isStaffApp ? 'ZeraSalon Nhân Viên' : 'ZeraSalon';
    const appIcon = isStaffApp ? 'icon-staff-192.png' : 'icon-192.png';

    const wrap = document.createElement('div');
    wrap.id = 'zera-pwa-guide';
    wrap.style.cssText =
      'position:fixed;inset:0;z-index:9999;background:rgba(10,28,20,0.68);display:flex;align-items:center;justify-content:center;padding:16px;';

    let title = `Cài App ${appName} về máy tính`;
    let sub = 'Tạo biểu tượng riêng ngoài Desktop & mở trực tiếp không cần trình duyệt';
    let stepsHTML = `
      <div style="display:flex;flex-direction:column;gap:10px;margin:14px 0;font-size:14px;color:#1b2c24">
        <div style="background:#f3f9f6;border:1px solid #d5e8de;border-radius:12px;padding:11px 13px">
          <strong>Cách 1 (Nhanh nhất trên Chrome / Edge):</strong> Bấm biểu tượng <strong>Cài đặt (màn hình có mũi tên ⬇)</strong> ở góc phải thanh địa chỉ web → bấm <strong>Cài đặt (Install)</strong>.
        </div>
        <div style="background:#f3f9f6;border:1px solid #d5e8de;border-radius:12px;padding:11px 13px">
          <strong>Cách 2:</strong> Bấm dấu <strong>⋮ (3 chấm)</strong> góc trên bên phải → chọn <strong>Lưu và chia sẻ / Ứng dụng</strong> → chọn <strong>Cài đặt ${appName}</strong>.
        </div>
      </div>`;

    if (ios) {
      title = `Cài ${appName} về iPhone / iPad`;
      sub = 'Mở toàn màn hình, đồng bộ dữ liệu trực tiếp với hệ thống';
      stepsHTML = `
        <div style="display:flex;flex-direction:column;gap:10px;margin:14px 0;font-size:14px;color:#1b2c24">
          <div style="background:#f3f9f6;border:1px solid #d5e8de;border-radius:12px;padding:11px 13px">
            <strong>Bước 1:</strong> Bấm nút <strong>Chia sẻ (⬆)</strong> ở thanh dưới cùng của trình duyệt Safari.
          </div>
          <div style="background:#f3f9f6;border:1px solid #d5e8de;border-radius:12px;padding:11px 13px">
            <strong>Bước 2:</strong> Cuộn xuống chọn <strong>"Thêm vào MH chính" (Add to Home Screen)</strong> → bấm <strong>Thêm</strong>.
          </div>
        </div>`;
    } else if (mobile) {
      title = `Cài ${appName} về điện thoại Android`;
      sub = 'Mở toàn màn hình, siêu nhẹ, chạy mượt mọi máy';
      stepsHTML = `
        <div style="display:flex;flex-direction:column;gap:10px;margin:14px 0;font-size:14px;color:#1b2c24">
          <div style="background:#f3f9f6;border:1px solid #d5e8de;border-radius:12px;padding:11px 13px">
            <strong>Bước 1:</strong> Bấm dấu <strong>⋮ (3 chấm)</strong> ở góc trên bên phải trình duyệt Chrome.
          </div>
          <div style="background:#f3f9f6;border:1px solid #d5e8de;border-radius:12px;padding:11px 13px">
            <strong>Bước 2:</strong> Chọn <strong>"Cài đặt ứng dụng"</strong> hoặc <strong>"Thêm vào màn hình chính"</strong> → bấm <strong>Cài đặt</strong>.
          </div>
        </div>`;
    }

    wrap.innerHTML = `
      <div style="background:#fff;border-radius:18px;max-width:440px;width:100%;padding:22px;box-shadow:0 16px 40px rgba(0,0,0,0.25);font-family:'Be Vietnam Pro',system-ui,sans-serif">
        <div style="display:flex;align-items:center;gap:12px;margin-bottom:6px">
          <img src="${appIcon}" alt="${appName}" style="width:44px;height:44px;border-radius:11px" />
          <div style="flex:1">
            <div style="font-weight:700;font-size:16px;color:#10261d">${title}</div>
            <div style="font-size:12.5px;color:#556b60">${sub}</div>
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
    showGuideModal();
  }

  document.addEventListener('click', (e) => {
    const btn = e.target.closest('[data-pwa-install]');
    if (btn) {
      e.preventDefault();
      triggerInstall();
    }
  });

  document.addEventListener('DOMContentLoaded', updateInstallButtons);
  window.ZeraPWA = { triggerInstall, isStandalone, isIOS, isMobile };
})();
