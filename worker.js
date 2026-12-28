// ZeraSalon Unified Cloudflare Worker (Static Assets + SePay Webhook + Resend Email OTP)
const DEFAULT_SUPABASE_URL = 'https://ufvsmunxwxawmogeajje.supabase.co';
const DEFAULT_SUPABASE_KEY = 'sb_publishable_NdXFaLYtSumrce6FVbfZwQ_8mm7busK';

function jsonRes(data, status = 200) {
  return new Response(JSON.stringify(data), {
    status,
    headers: {
      'Content-Type': 'application/json; charset=utf-8',
      'Access-Control-Allow-Origin': '*',
    },
  });
}

function corsPreflight() {
  return new Response(null, {
    headers: {
      'Access-Control-Allow-Origin': '*',
      'Access-Control-Allow-Methods': 'GET, POST, OPTIONS',
      'Access-Control-Allow-Headers': 'Content-Type, Authorization',
    },
  });
}

function addDaysFromISO(baseISO, days) {
  const now = new Date();
  const today = `${now.getFullYear()}-${String(now.getMonth() + 1).padStart(2, '0')}-${String(now.getDate()).padStart(2, '0')}`;
  const startStr = baseISO && baseISO > today ? baseISO : today;
  const d = new Date(startStr + 'T00:00:00Z');
  d.setUTCDate(d.getUTCDate() + Number(days || 30));
  return d.toISOString().slice(0, 10);
}

async function sbRequest(env, path, opts = {}) {
  const url = (env.SUPABASE_URL || DEFAULT_SUPABASE_URL).replace(/\/+$/, '');
  const key = env.SUPABASE_KEY || DEFAULT_SUPABASE_KEY;
  const res = await fetch(`${url}/rest/v1/${path}`, {
    ...opts,
    headers: {
      apikey: key,
      Authorization: `Bearer ${key}`,
      'Content-Type': 'application/json',
      ...(opts.headers || {}),
    },
  });
  if (!res.ok) {
    const txt = await res.text();
    throw new Error(`Supabase ${res.status}: ${txt.slice(0, 200)}`);
  }
  if (res.status === 204) return null;
  const txt = await res.text();
  return txt ? JSON.parse(txt) : null;
}

// ===== CRYPTO HELPERS CHO MÃ OTP KHÔNG CẦN BẢNG PHỤ (STATELESS HMAC-SHA256) =====
async function sha256Hex(str) {
  const buf = await crypto.subtle.digest('SHA-256', new TextEncoder().encode(str));
  return Array.from(new Uint8Array(buf))
    .map((b) => b.toString(16).padStart(2, '0'))
    .join('');
}

async function hmacSign(secret, data) {
  const key = await crypto.subtle.importKey(
    'raw',
    new TextEncoder().encode(secret),
    { name: 'HMAC', hash: 'SHA-256' },
    false,
    ['sign']
  );
  const sig = await crypto.subtle.sign('HMAC', key, new TextEncoder().encode(data));
  return Array.from(new Uint8Array(sig))
    .map((b) => b.toString(16).padStart(2, '0'))
    .join('');
}

function toBase64Url(str) {
  const bytes = new TextEncoder().encode(str);
  let bin = '';
  bytes.forEach((b) => (bin += String.fromCharCode(b)));
  return btoa(bin).replace(/\+/g, '-').replace(/\//g, '_').replace(/=+$/, '');
}

function fromBase64Url(b64) {
  const pad = b64.replace(/-/g, '+').replace(/_/g, '/');
  const bin = atob(pad);
  const bytes = new Uint8Array(bin.length);
  for (let i = 0; i < bin.length; i++) bytes[i] = bin.charCodeAt(i);
  return new TextDecoder().decode(bytes);
}

// ===== GỬI EMAIL QUA RESEND API =====
async function sendResendEmail(env, { to, subject, html }) {
  if (!env.RESEND_API_KEY) {
    throw new Error('Hệ thống chưa cấu hình RESEND_API_KEY trên Cloudflare Worker.');
  }
  const from = env.RESEND_FROM || 'ZeraSalon <no-reply@zerasalon.ap.vn>';
  const res = await fetch('https://api.resend.com/emails', {
    method: 'POST',
    headers: {
      Authorization: `Bearer ${env.RESEND_API_KEY}`,
      'Content-Type': 'application/json',
    },
    body: JSON.stringify({ from, to: [to], subject, html }),
  });
  const data = await res.json().catch(() => ({}));
  if (!res.ok) {
    const msg = data.message || data.error || `Resend lỗi HTTP ${res.status}`;
    throw new Error(msg);
  }
  return data;
}

function buildOtpEmailHTML({ otp, purpose, salonName }) {
  const titleMap = {
    register: 'Xác minh Email đăng ký ZeraSalon',
    reset: 'Mã xác thực đặt lại mật khẩu ZeraSalon',
    admin_reset: 'Mã xác thực khôi phục mật khẩu Quản trị',
  };
  const descMap = {
    register: `Chào mừng <strong>${salonName || 'bạn'}</strong> đến với ZeraSalon! Nhập mã xác thực 6 số bên dưới để hoàn tất đăng ký tài khoản Salon:`,
    reset: 'Chúng tôi nhận được yêu cầu đặt lại mật khẩu cho tài khoản Chủ Salon của bạn. Nhập mã xác thực 6 số bên dưới để tiếp tục:',
    admin_reset: 'Nhập mã xác thực 6 số bên dưới để đặt lại mật khẩu cổng quản trị:',
  };
  const title = titleMap[purpose] || titleMap.register;
  const desc = descMap[purpose] || descMap.register;

  return `
    <div style="font-family:'Segoe UI',Arial,sans-serif;background:#f4f8f5;padding:28px 16px;color:#12231b">
      <div style="max-width:520px;margin:0 auto;background:#ffffff;border-radius:16px;overflow:hidden;border:1px solid #d8e6de">
        <div style="background:linear-gradient(135deg,#1b7f56,#0e241b);padding:22px 24px;color:#ffffff;text-align:center">
          <div style="font-size:22px;font-weight:700;letter-spacing:0.3px">☀ ZeraSalon</div>
          <div style="font-size:12.5px;color:#b8e2ce;margin-top:4px">Nền tảng Quản lý Salon Tóc &amp; Spa Chuyên Nghiệp</div>
        </div>
        <div style="padding:26px 24px">
          <h2 style="margin:0 0 12px;font-size:18px;color:#10261d">${title}</h2>
          <p style="margin:0 0 20px;font-size:14px;line-height:1.6;color:#3d5348">${desc}</p>
          <div style="background:#f2fbf7;border:2px dashed #1b7f56;border-radius:14px;padding:18px;text-align:center;margin-bottom:20px">
            <div style="font-size:12px;color:#52685d;text-transform:uppercase;letter-spacing:1px;margin-bottom:6px">Mã xác thực của bạn</div>
            <div style="font-size:34px;font-weight:800;letter-spacing:8px;color:#1b7f56">${otp}</div>
          </div>
          <p style="margin:0 0 8px;font-size:13px;color:#52685d">• Mã có hiệu lực trong <strong>10 phút</strong>.</p>
          <p style="margin:0;font-size:13px;color:#52685d">• Không chia sẻ mã này cho bất kỳ ai. Nếu bạn không thực hiện yêu cầu này, hãy bỏ qua email.</p>
        </div>
        <div style="background:#f8fbf9;padding:14px 24px;text-align:center;font-size:12px;color:#6c8277;border-top:1px solid #e6efe9">
          © 2026 ZeraSalon · <a href="https://zerasalon.ap.vn" style="color:#1b7f56;text-decoration:none">zerasalon.ap.vn</a>
        </div>
      </div>
    </div>
  `;
}

function buildPaymentReceiptHTML({ salonName, planName, amount, orderCode, newExpiresAt }) {
  const money = `${Math.round(Number(amount) || 0).toLocaleString('vi-VN')} đ`;
  return `
    <div style="font-family:'Segoe UI',Arial,sans-serif;background:#f4f8f5;padding:28px 16px;color:#12231b">
      <div style="max-width:520px;margin:0 auto;background:#ffffff;border-radius:16px;overflow:hidden;border:1px solid #d8e6de">
        <div style="background:linear-gradient(135deg,#1b7f56,#0e241b);padding:22px 24px;color:#ffffff;text-align:center">
          <div style="font-size:22px;font-weight:700">☀ ZeraSalon</div>
          <div style="font-size:13px;color:#f5d57a;margin-top:4px">Xác nhận gia hạn gói dịch vụ thành công</div>
        </div>
        <div style="padding:24px">
          <p style="font-size:14.5px;margin:0 0 16px">Xin chào <strong>${salonName}</strong>,</p>
          <p style="font-size:14px;color:#3d5348;margin:0 0 16px">Hệ thống đã nhận thanh toán thành công và tự động gia hạn tài khoản của bạn:</p>
          <div style="background:#f8fbf9;border:1px solid #d8e6de;border-radius:12px;padding:14px;font-size:14px;line-height:1.9">
            <div>• Mã giao dịch: <strong>${orderCode}</strong></div>
            <div>• Gói dịch vụ: <strong>${planName}</strong></div>
            <div>• Số tiền đã thanh toán: <strong style="color:#1b7f56">${money}</strong></div>
            <div>• Hạn sử dụng mới: <strong style="color:#1b7f56">${newExpiresAt}</strong></div>
          </div>
          <div style="text-align:center;margin-top:20px">
            <a href="https://zerasalon.ap.vn/quanly.html" style="display:inline-block;background:#1b7f56;color:#fff;padding:11px 22px;border-radius:10px;text-decoration:none;font-weight:700;font-size:14px">Mở ZeraSalon ngay →</a>
          </div>
        </div>
      </div>
    </div>
  `;
}

async function handleSendOtp(request, env) {
  if (request.method === 'OPTIONS') return corsPreflight();
  if (request.method !== 'POST') return jsonRes({ ok: false, error: 'Method not allowed' }, 405);

  try {
    const body = await request.json();
    const email = String(body.email || '').trim().toLowerCase();
    const purpose = String(body.purpose || 'register').trim();
    const salonName = String(body.salonName || '').trim();

    if (!email || !/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email)) {
      return jsonRes({ ok: false, error: 'Địa chỉ Email không hợp lệ.' }, 400);
    }

    const secret = env.OTP_SECRET || env.RESEND_API_KEY;
    if (!secret) {
      return jsonRes({ ok: false, error: 'Hệ thống chưa bật gửi Email (thiếu RESEND_API_KEY trên Cloudflare).' }, 503);
    }

    // Sinh mã OTP 6 số ngẫu nhiên chuẩn mật mã
    const randArr = new Uint32Array(1);
    crypto.getRandomValues(randArr);
    const otp = String(100000 + (randArr[0] % 900000));
    const salt = String(Date.now().toString(36));
    const exp = Date.now() + 10 * 60 * 1000; // 10 phút
    const otpHash = await sha256Hex(`${otp}::${salt}::${email}::${purpose}`);

    const payloadB64 = toBase64Url(JSON.stringify({ email, purpose, exp, salt, otpHash }));
    const sig = await hmacSign(secret, payloadB64);
    const token = `${payloadB64}.${sig}`;

    const subjectMap = {
      register: `[ZeraSalon] Mã xác thực đăng ký: ${otp}`,
      reset: `[ZeraSalon] Mã đặt lại mật khẩu: ${otp}`,
      admin_reset: `[ZeraSalon] Mã khôi phục quản trị: ${otp}`,
    };

    await sendResendEmail(env, {
      to: email,
      subject: subjectMap[purpose] || subjectMap.register,
      html: buildOtpEmailHTML({ otp, purpose, salonName }),
    });

    return jsonRes({ ok: true, token, expiresInMinutes: 10 });
  } catch (err) {
    return jsonRes({ ok: false, error: err.message || 'Không gửi được email xác thực.' }, 500);
  }
}

async function handleVerifyOtp(request, env) {
  if (request.method === 'OPTIONS') return corsPreflight();
  if (request.method !== 'POST') return jsonRes({ ok: false, error: 'Method not allowed' }, 405);

  try {
    const body = await request.json();
    const email = String(body.email || '').trim().toLowerCase();
    const code = String(body.code || '').trim();
    const purpose = String(body.purpose || 'register').trim();
    const token = String(body.token || '').trim();

    if (!email || !code || !token || !token.includes('.')) {
      return jsonRes({ ok: false, error: 'Thiếu mã xác thực OTP hoặc chưa bấm Gửi mã.' }, 400);
    }

    const secret = env.OTP_SECRET || env.RESEND_API_KEY;
    if (!secret) {
      return jsonRes({ ok: false, error: 'Hệ thống chưa bật xác thực Email.' }, 503);
    }

    const [payloadB64, sig] = token.split('.');
    const expectedSig = await hmacSign(secret, payloadB64);
    if (sig !== expectedSig) {
      return jsonRes({ ok: false, error: 'Phiên mã xác thực không hợp lệ. Vui lòng gửi lại mã mới.' }, 400);
    }

    const data = JSON.parse(fromBase64Url(payloadB64));
    if (Date.now() > Number(data.exp || 0)) {
      return jsonRes({ ok: false, error: 'Mã xác thực đã hết hạn (quá 10 phút). Vui lòng gửi lại mã mới.' }, 400);
    }
    if (data.email !== email || data.purpose !== purpose) {
      return jsonRes({ ok: false, error: 'Email không khớp với mã đã gửi.' }, 400);
    }

    const checkHash = await sha256Hex(`${code}::${data.salt}::${email}::${purpose}`);
    if (checkHash !== data.otpHash) {
      return jsonRes({ ok: false, error: 'Mã xác thực 6 số không đúng. Vui lòng kiểm tra lại email.' }, 400);
    }

    return jsonRes({ ok: true, verified: true });
  } catch (err) {
    return jsonRes({ ok: false, error: err.message || 'Lỗi xác thực mã OTP.' }, 500);
  }
}

async function handleSePayWebhook(request, env) {
  if (request.method === 'OPTIONS') return corsPreflight();
  if (request.method === 'GET') {
    return jsonRes({ ok: true, service: 'ZeraSalon SePay Webhook', endpoint: '/api/sepay-webhook' });
  }
  if (request.method !== 'POST') {
    return jsonRes({ success: false, message: 'Method not allowed' }, 405);
  }

  try {
    if (env.SEPAY_API_KEY) {
      const auth = request.headers.get('Authorization') || '';
      const expected = `Apikey ${env.SEPAY_API_KEY}`;
      if (auth.trim() !== expected && auth.trim() !== `Bearer ${env.SEPAY_API_KEY}`) {
        return jsonRes({ success: false, message: 'Unauthorized Apikey' }, 401);
      }
    }

    const rawBody = await request.text();
    let payload = {};
    try {
      payload = rawBody ? JSON.parse(rawBody) : {};
    } catch (_) {
      return jsonRes({ success: true, ignored: 'non_json_payload' });
    }

    if (payload.transferType && String(payload.transferType).toLowerCase() !== 'in') {
      return jsonRes({ success: true, ignored: 'not_incoming_transfer' });
    }

    const textToScan = `${payload.content || ''} ${payload.description || ''} ${payload.code || ''}`.toUpperCase();
    const match = textToScan.match(/ZERA\d{6}/);
    if (!match) {
      return jsonRes({ success: true, received: true, ignored: 'no_zera_order_code' });
    }

    const orderCode = match[0];
    const amount = Number(payload.transferAmount || 0);
    const txId = String(payload.id || payload.referenceCode || 'SEPAY');

    const orders = await sbRequest(
      env,
      `zera_payment_orders?order_code=eq.${encodeURIComponent(orderCode)}&select=*&limit=1`
    );
    const order = orders && orders[0];
    if (!order) {
      return jsonRes({ success: true, ignored: 'order_not_found', orderCode });
    }
    if (order.status === 'paid') {
      return jsonRes({ success: true, already_paid: true, orderCode });
    }
    if (amount < Number(order.amount || 0)) {
      return jsonRes({
        success: true,
        ignored: 'insufficient_amount',
        orderCode,
        received: amount,
        required: order.amount,
      });
    }

    await sbRequest(env, `zera_payment_orders?id=eq.${encodeURIComponent(order.id)}`, {
      method: 'PATCH',
      headers: { Prefer: 'return=minimal' },
      body: JSON.stringify({
        status: 'paid',
        sepay_tx_id: txId,
        paid_at: new Date().toISOString(),
      }),
    });

    const tenants = await sbRequest(
      env,
      `zera_tenants?id=eq.${encodeURIComponent(order.tenant_id)}&select=id,salon_name,expires_at,plan,status,users&limit=1`
    );
    const tenant = tenants && tenants[0];
    let newExpiresAt = '';
    if (tenant) {
      newExpiresAt = addDaysFromISO(tenant.expires_at, order.days);
      await sbRequest(env, `zera_tenants?id=eq.${encodeURIComponent(tenant.id)}`, {
        method: 'PATCH',
        headers: { Prefer: 'return=minimal' },
        body: JSON.stringify({
          plan: order.plan_name,
          expires_at: newExpiresAt,
          status: 'active',
          updated_at: new Date().toISOString(),
        }),
      });

      // Tự động gửi email xác nhận gia hạn nếu Chủ Salon đã có Email và hệ thống đã bật Resend
      const ownerUser = Array.isArray(tenant.users) ? tenant.users.find((u) => u.role === 'owner') : null;
      const ownerEmail = ownerUser && ownerUser.email;
      if (ownerEmail && env.RESEND_API_KEY) {
        try {
          await sendResendEmail(env, {
            to: ownerEmail,
            subject: `[ZeraSalon] Gia hạn thành công ${order.plan_name} (${orderCode})`,
            html: buildPaymentReceiptHTML({
              salonName: tenant.salon_name || order.salon_name,
              planName: order.plan_name,
              amount: order.amount,
              orderCode,
              newExpiresAt,
            }),
          });
        } catch (_) {}
      }
    }

    return jsonRes({
      success: true,
      orderCode,
      tenantId: order.tenant_id,
      newExpiresAt,
      txId,
    });
  } catch (err) {
    return jsonRes({ success: false, error: err.message }, 500);
  }
}

export default {
  async fetch(request, env) {
    const url = new URL(request.url);
    const p = url.pathname;
    if (p === '/api/sepay-webhook' || p === '/api/sepay-webhook/') {
      return handleSePayWebhook(request, env);
    }
    if (p === '/api/send-otp') {
      return handleSendOtp(request, env);
    }
    if (p === '/api/verify-otp') {
      return handleVerifyOtp(request, env);
    }
    if (p === '/api/email-status') {
      return jsonRes({
        ok: true,
        configured: Boolean(env.RESEND_API_KEY),
        from: env.RESEND_FROM || 'ZeraSalon <no-reply@zerasalon.ap.vn>',
      });
    }
    if (env.ASSETS) {
      return env.ASSETS.fetch(request);
    }
    return new Response('Not Found', { status: 404 });
  },
};
