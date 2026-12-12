/**
 * 役割: 招待医師の医籍番号認証、5回失敗30分ロック、セッショントークン検証、メアド双方更新サービス
 * 依存するファイル: 00_Config.gs, 01_Util_Date.gs, 01_Util_Text.gs, 10_Repo_Doctor.gs, 10_Repo_Entry.gs
 */
const SvcAuth = (() => {
  const PROP_SESSION_SECRET = 'APP_SESSION_SECRET_V1';
  const CACHE_FAIL_PREFIX = 'AUTH_FAIL_V1_';
  const CACHE_GLOBAL_FAIL_KEY = 'AUTH_GLOBAL_FAIL_MIN_V1';
  const SESSION_TTL_MS = 12 * 60 * 60 * 1000; // 12時間有効

  /** セッション署名用の内部シークレットを取得（初回のみ自動生成してScriptPropertiesに保存） */
  function getSessionSecret() {
    const props = PropertiesService.getScriptProperties();
    let sec = props.getProperty(PROP_SESSION_SECRET);
    if (!sec) {
      sec = Utilities.getUuid() + Utilities.getUuid();
      props.setProperty(PROP_SESSION_SECRET, sec);
    }
    return sec;
  }

  /** HMAC-SHA256署名をHex文字列で返す */
  function hmacHex(message, secret) {
    const sig = Utilities.computeHmacSha256Signature(message, secret, Utilities.Charset.UTF_8);
    return sig.map(b => ('0' + (b & 0xff).toString(16)).slice(-2)).join('');
  }

  /** クライアント端末トークンに対するロック状態を取得する */
  function getLockState(clientToken) {
    const cache = CacheService.getScriptCache();
    const raw = cache.get(CACHE_FAIL_PREFIX + clientToken);
    if (!raw) return { failCount: 0, lockedUntilMs: 0 };
    try {
      return JSON.parse(raw);
    } catch (e) {
      return { failCount: 0, lockedUntilMs: 0 };
    }
  }

  /** 失敗回数を加算し、5回連続失敗で30分ロックを設定する */
  function recordAuthFailure(clientToken) {
    const cache = CacheService.getScriptCache();
    const lockSec = Config.RULES.AUTH_LOCK_MINUTES * 60;
    const prev = getLockState(clientToken);
    const nextCount = (prev.failCount || 0) + 1;
    const nowMs = Date.now();
    const lockedUntilMs = nextCount >= Config.RULES.AUTH_MAX_FAILS
      ? nowMs + lockSec * 1000
      : 0;

    cache.put(
      CACHE_FAIL_PREFIX + clientToken,
      JSON.stringify({ failCount: nextCount, lockedUntilMs }),
      lockSec
    );

    // システム全体の短時間総当たりレート制限（1分あたり上限）
    const gRaw = Number(cache.get(CACHE_GLOBAL_FAIL_KEY) || '0') + 1;
    cache.put(CACHE_GLOBAL_FAIL_KEY, String(gRaw), 60);

    return { failCount: nextCount, lockedUntilMs };
  }

  /** 認証成功時に端末の失敗カウントをクリアする */
  function clearAuthFailure(clientToken) {
    CacheService.getScriptCache().remove(CACHE_FAIL_PREFIX + clientToken);
  }

  /** 署名付きセッショントークンを発行する（改ざん防止） */
  function issueSessionToken(licenseNo, clientToken) {
    const exp = Date.now() + SESSION_TTL_MS;
    const payload = `${licenseNo}|${clientToken}|${exp}`;
    const sig = hmacHex(payload, getSessionSecret());
    return Utilities.base64EncodeWebSafe(`${payload}|${sig}`);
  }

  /** セッショントークンを検証し、有効な招待医師オブジェクトを返す */
  function verifySession(sessionToken, clientToken) {
    const cleanClient = UtilText.cleanText(clientToken) || 'unknown';
    if (!sessionToken) throw new Error('セッションが切れました。再度医籍番号でログインしてください。');

    let decoded = '';
    try {
      decoded = Utilities.newBlob(Utilities.base64DecodeWebSafe(sessionToken)).getDataAsString('UTF-8');
    } catch (e) {
      throw new Error('認証トークンが無効です。再度ログインしてください。');
    }

    const parts = decoded.split('|');
    if (parts.length !== 4) throw new Error('認証トークン形式が不正です。');
    const [licenseNo, tokClient, expStr, sig] = parts;
    const expectedSig = hmacHex(`${licenseNo}|${tokClient}|${expStr}`, getSessionSecret());

    if (sig !== expectedSig || tokClient !== cleanClient) {
      throw new Error('認証セッションが一致しません。再度ログインしてください。');
    }
    if (Date.now() > Number(expStr)) {
      throw new Error('ログイン有効期限が切れました。再度医籍番号を入力してください。');
    }

    const doctor = findActiveInvitedDoctor(licenseNo);
    if (!doctor) {
      throw new Error('招待医師の有効権限が確認できません。事務局へお問い合わせください。');
    }
    return doctor;
  }

  /** 招待医師シートから有効な医師1名を検索する（メール空欄時は医師マスタから動的補完） */
  function findActiveInvitedDoctor(licenseNo) {
    const cleanLic = UtilText.cleanText(licenseNo);
    if (!cleanLic) return null;
    const invited = RepoEntry.getInvitedDoctors();
    const hit = invited.find(d => d.licenseNo === cleanLic && d.isActive);
    if (!hit) return null;

    if (!hit.email || !hit.name) {
      try {
        const { map } = RepoDoctor.loadDoctorMasterMap();
        const m = map[cleanLic];
        if (m) {
          if (!hit.name && m.name) hit.name = m.name;
          if (!hit.email && m.email) hit.email = m.email;
        }
      } catch (e) {
        // 医師マスタ一時読込障害時は招待医師シートの値のみで継続
      }
    }
    return hit;
  }

  /** 画面No.1: 医籍番号ログイン処理 */
  function loginWithLicenseNo(licenseNoInput, clientTokenInput) {
    const clientToken = UtilText.cleanText(clientTokenInput) || 'no-token';
    const licenseNo = UtilText.cleanText(licenseNoInput);
    const cache = CacheService.getScriptCache();

    // 1. 全体レート制限チェック
    if (Number(cache.get(CACHE_GLOBAL_FAIL_KEY) || '0') >= Config.RULES.GLOBAL_FAIL_LIMIT_PER_MIN) {
      RepoEntry.appendAccessLog(clientToken, licenseNo, '認証', '一時制限', '全体レート制限発動');
      return { ok: false, locked: true, message: 'アクセスが集中しているか連続エラーが発生しています。1分ほど待ってから再度お試しください。' };
    }

    // 2. 端末ロックチェック
    const lockState = getLockState(clientToken);
    if (lockState.lockedUntilMs && Date.now() < lockState.lockedUntilMs) {
      const remainMin = Math.max(1, Math.ceil((lockState.lockedUntilMs - Date.now()) / 60000));
      RepoEntry.appendAccessLog(clientToken, licenseNo, '認証', 'ロック中拒否', `残り約${remainMin}分`);
      return {
        ok: false,
        locked: true,
        message: `認証に${Config.RULES.AUTH_MAX_FAILS}回連続で失敗したためロックされています。あと約${remainMin}分後に再度お試しください。`
      };
    }

    if (!licenseNo) {
      return { ok: false, locked: false, message: '医籍番号（半角数字）を入力してください。' };
    }

    const doctor = findActiveInvitedDoctor(licenseNo);
    if (!doctor) {
      const fail = recordAuthFailure(clientToken);
      const isNowLocked = Boolean(fail.lockedUntilMs);
      RepoEntry.appendAccessLog(
        clientToken, licenseNo, '認証', isNowLocked ? '失敗(ロック発動)' : '失敗',
        `連続失敗 ${fail.failCount}回目`
      );
      const msg = isNowLocked
        ? `認証に${Config.RULES.AUTH_MAX_FAILS}回連続で失敗したため、${Config.RULES.AUTH_LOCK_MINUTES}分間ロックされました。`
        : `医籍番号が招待リストに登録されていないか無効です。（残り試行回数: ${Config.RULES.AUTH_MAX_FAILS - fail.failCount}回）`;
      return { ok: false, locked: isNowLocked, message: msg };
    }

    clearAuthFailure(clientToken);
    const sessionToken = issueSessionToken(doctor.licenseNo, clientToken);
    RepoEntry.appendAccessLog(clientToken, doctor.licenseNo, '認証', '成功', `${doctor.name} (${doctor.area}/${doctor.dept})`);

    return {
      ok: true,
      sessionToken,
      doctor: {
        licenseNo: doctor.licenseNo,
        name: doctor.name,
        area: doctor.area,
        dept: doctor.dept,
        email: doctor.email
      }
    };
  }

  /** 画面No.3: 医師本人によるメールアドレス確認・変更（招待医師シート＋医師マスタ双方更新） */
  function confirmOrUpdateEmail(sessionToken, clientToken, newEmailInput) {
    const doctor = verifySession(sessionToken, clientToken);
    const cleanNew = UtilText.cleanText(newEmailInput);

    if (!cleanNew) throw new Error('メールアドレスを入力してください。');
    if (cleanNew === doctor.email) {
      RepoEntry.appendAccessLog(clientToken, doctor.licenseNo, '医師情報確認', '確認OK(変更なし)', cleanNew);
      return { ok: true, changed: false, email: doctor.email, message: '医師情報を確認しました。' };
    }

    const lock = LockService.getScriptLock();
    lock.waitLock(15000);
    try {
      const res = RepoDoctor.updateDoctorEmailBoth(doctor.licenseNo, cleanNew);
      RepoEntry.appendAccessLog(
        clientToken, doctor.licenseNo, 'メアド変更', '成功',
        `旧:${res.oldEmail} -> 新:${res.newEmail} (招待:${res.updatedInvited}/マスタ:${res.updatedMaster})`
      );
      return {
        ok: true,
        changed: true,
        email: res.newEmail,
        message: 'メールアドレスを更新しました。※ドクターサイト側の登録アドレス変更も必要な場合は、あわせてドクターサイトマイページよりご変更をお願いいたします。'
      };
    } finally {
      lock.releaseLock();
    }
  }

  return Object.freeze({
    verifySession,
    loginWithLicenseNo,
    confirmOrUpdateEmail
  });
})();