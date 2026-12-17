using System.Security.Cryptography;
using System.Text;

namespace AsfitSummaryTool;

public static class DashboardEncryptor
{
    private const int Pbkdf2Iterations = 210_000;

    public static void WriteEncryptedHtml(string plainHtmlPath, string encryptedOutputPath, string password, string generatedAt)
    {
        string plainHtml = File.ReadAllText(plainHtmlPath, Encoding.UTF8);
        byte[] plainBytes = Encoding.UTF8.GetBytes(plainHtml);

        byte[] salt = RandomNumberGenerator.GetBytes(16);
        byte[] iv = RandomNumberGenerator.GetBytes(12);
        byte[] key = Rfc2898DeriveBytes.Pbkdf2(
            Encoding.UTF8.GetBytes(password),
            salt,
            Pbkdf2Iterations,
            HashAlgorithmName.SHA256,
            32);

        byte[] cipher = new byte[plainBytes.Length];
        byte[] tag = new byte[16];
        using (var aes = new AesGcm(key, 16))
        {
            aes.Encrypt(iv, plainBytes, cipher, tag);
        }

        // Web Crypto API AES-GCM expects ciphertext || 16-byte authentication tag
        byte[] combined = new byte[cipher.Length + tag.Length];
        Buffer.BlockCopy(cipher, 0, combined, 0, cipher.Length);
        Buffer.BlockCopy(tag, 0, combined, cipher.Length, tag.Length);

        string saltB64 = Convert.ToBase64String(salt);
        string ivB64 = Convert.ToBase64String(iv);
        string payloadB64 = Convert.ToBase64String(combined);

        string? dir = Path.GetDirectoryName(encryptedOutputPath);
        if (!string.IsNullOrWhiteSpace(dir)) Directory.CreateDirectory(dir);

        string wrapper = WrapperTemplate
            .Replace("__GENERATED_AT__", EscapeHtml(generatedAt))
            .Replace("__ITERATIONS__", Pbkdf2Iterations.ToString())
            .Replace("__SALT_B64__", saltB64)
            .Replace("__IV_B64__", ivB64)
            .Replace("__PAYLOAD_B64__", payloadB64);

        File.WriteAllText(encryptedOutputPath, wrapper, new UTF8Encoding(false));
    }

    private static string EscapeHtml(string s)
        => s.Replace("&", "&amp;").Replace("<", "&lt;").Replace(">", "&gt;").Replace("\"", "&quot;");

    private const string WrapperTemplate = """
<!DOCTYPE html>
<html lang="zh-Hant">
<head>
<meta charset="UTF-8" />
<meta name="viewport" content="width=device-width, initial-scale=1.0" />
<meta name="robots" content="noindex, nofollow" />
<title>As-fit Plantroom Drawing Dashboard — 登入</title>
<style>
  * { box-sizing: border-box; }
  body {
    margin: 0;
    min-height: 100vh;
    display: flex;
    align-items: center;
    justify-content: center;
    padding: 20px;
    background: linear-gradient(135deg, #0f172a 0%, #1e3a8a 100%);
    font-family: "Microsoft JhengHei", "PingFang TC", "Segoe UI", system-ui, sans-serif;
    color: #0f172a;
  }
  .card {
    width: 100%;
    max-width: 420px;
    background: #ffffff;
    border-radius: 16px;
    padding: 32px 28px;
    box-shadow: 0 20px 50px rgba(15, 23, 42, 0.35);
  }
  .badge {
    display: inline-block;
    font-size: 12px;
    font-weight: 700;
    color: #1e40af;
    background: #dbeafe;
    padding: 4px 10px;
    border-radius: 999px;
    margin-bottom: 12px;
  }
  h1 {
    margin: 0 0 6px 0;
    font-size: 20px;
    line-height: 1.3;
  }
  .sub {
    margin: 0 0 22px 0;
    font-size: 13px;
    color: #64748b;
  }
  label {
    display: block;
    font-size: 13px;
    font-weight: 600;
    margin-bottom: 6px;
    color: #334155;
  }
  input[type="password"] {
    width: 100%;
    padding: 11px 14px;
    font-size: 15px;
    border: 1.5px solid #cbd5e1;
    border-radius: 10px;
    outline: none;
    transition: border-color .15s;
  }
  input[type="password"]:focus {
    border-color: #2563eb;
  }
  .row {
    display: flex;
    align-items: center;
    justify-content: space-between;
    margin: 12px 0 18px 0;
    font-size: 13px;
    color: #475569;
  }
  .chk {
    display: flex;
    align-items: center;
    gap: 6px;
    cursor: pointer;
    user-select: none;
  }
  button {
    width: 100%;
    padding: 12px;
    font-size: 15px;
    font-weight: 700;
    color: #ffffff;
    background: #1e40af;
    border: none;
    border-radius: 10px;
    cursor: pointer;
    transition: background .15s;
  }
  button:hover { background: #1d4ed8; }
  button:disabled { opacity: .6; cursor: wait; }
  .err {
    margin-top: 12px;
    font-size: 13px;
    color: #b91c1c;
    background: #fee2e2;
    padding: 9px 12px;
    border-radius: 8px;
    display: none;
  }
  .meta {
    margin-top: 18px;
    padding-top: 14px;
    border-top: 1px solid #e2e8f0;
    font-size: 12px;
    color: #64748b;
    display: flex;
    justify-content: space-between;
    gap: 8px;
  }
</style>
</head>
<body>
  <div class="card">
    <div class="badge">AES-256 加密保護</div>
    <h1>As-fit Plantroom Drawing Dashboard</h1>
    <p class="sub">請輸入團隊共用密碼以檢視最新圖紙進度（香港／內地適用）</p>
    <form id="loginForm">
      <label for="pwdInput">存取密碼</label>
      <input id="pwdInput" type="password" autocomplete="current-password" placeholder="請輸入密碼" required autofocus />
      <div class="row">
        <label class="chk" style="margin:0;font-weight:400">
          <input id="rememberChk" type="checkbox" checked />
          在此瀏覽器記住密碼（按 F5 直接睇最新）
        </label>
      </div>
      <button id="submitBtn" type="submit">解鎖並開啟 Dashboard</button>
      <div id="errBox" class="err"></div>
    </form>
    <div class="meta">
      <span>最新資料：__GENERATED_AT__</span>
      <span>TBIM Team</span>
    </div>
  </div>

<script>
const ENC = {
  iter: __ITERATIONS__,
  salt: "__SALT_B64__",
  iv: "__IV_B64__",
  data: "__PAYLOAD_B64__"
};
const STORAGE_KEY = "tbim_asfit_dashboard_pwd_v1";

function b64ToBytes(b64) {
  const bin = atob(b64);
  const arr = new Uint8Array(bin.length);
  for (let i = 0; i < bin.length; i++) arr[i] = bin.charCodeAt(i);
  return arr;
}

async function decryptDashboard(password) {
  if (!window.crypto || !window.crypto.subtle) {
    throw new Error("HTTPS_REQUIRED");
  }
  const enc = new TextEncoder();
  const baseKey = await crypto.subtle.importKey(
    "raw",
    enc.encode(password),
    "PBKDF2",
    false,
    ["deriveKey"]
  );
  const aesKey = await crypto.subtle.deriveKey(
    { name: "PBKDF2", salt: b64ToBytes(ENC.salt), iterations: ENC.iter, hash: "SHA-256" },
    baseKey,
    { name: "AES-GCM", length: 256 },
    false,
    ["decrypt"]
  );
  const decrypted = await crypto.subtle.decrypt(
    { name: "AES-GCM", iv: b64ToBytes(ENC.iv) },
    aesKey,
    b64ToBytes(ENC.data)
  );
  return new TextDecoder("utf-8").decode(decrypted);
}

function showError(msg) {
  const el = document.getElementById("errBox");
  el.textContent = msg;
  el.style.display = "block";
}

async function tryUnlock(password, saveOnSuccess, silentFail) {
  const btn = document.getElementById("submitBtn");
  btn.disabled = true;
  btn.textContent = "解密中...";
  try {
    const html = await decryptDashboard(password);
    if (saveOnSuccess) {
      try { localStorage.setItem(STORAGE_KEY, password); } catch {}
    } else {
      try { localStorage.removeItem(STORAGE_KEY); } catch {}
    }
    document.open();
    document.write(html);
    document.close();
  } catch (e) {
    btn.disabled = false;
    btn.textContent = "解鎖並開啟 Dashboard";
    if (e && e.message === "HTTPS_REQUIRED") {
      showError("請經由 HTTPS 網址（或 localhost）開啟此加密頁面。");
    } else if (!silentFail) {
      showError("密碼不正確，請重新輸入。");
    } else {
      try { localStorage.removeItem(STORAGE_KEY); } catch {}
    }
  }
}

document.getElementById("loginForm").addEventListener("submit", (ev) => {
  ev.preventDefault();
  document.getElementById("errBox").style.display = "none";
  const pwd = document.getElementById("pwdInput").value;
  const rem = document.getElementById("rememberChk").checked;
  if (!pwd) return;
  tryUnlock(pwd, rem, false);
});

(function autoUnlockIfSaved() {
  try {
    const params = new URLSearchParams(window.location.search);
    if (params.get("logout") === "1") {
      localStorage.removeItem(STORAGE_KEY);
      return;
    }
    const saved = localStorage.getItem(STORAGE_KEY);
    if (saved) {
      document.getElementById("pwdInput").value = saved;
      tryUnlock(saved, true, true);
    }
  } catch {}
})();
</script>
</body>
</html>
""";
}
