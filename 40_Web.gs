/**
 * 役割: 応募者専用サイト・管理者専用サイトの全画面ルーティング（doGet）と api_* 入口関数
 * 依存するファイル: 00_Config.gs, 30_Svc_Auth.gs, 30_Svc_Slots.gs, 30_Svc_Entry.gs, SvcDoctorWorkdayGuard.gs, 41_AdminWeb.gs
 */

function includeHtml(filename) {
  return HtmlService.createHtmlOutputFromFile(filename).getContent();
}

function getLogoDataUrlFromDrive() {
  const candidateIds = [
    '1nbCfWbK5GAZuBSUtYBLnAxhdzJrqYAqG',
    '17vn-u7Rrg8GZ3CZ3bNsxCsifXjy72xlm',
    '1N-4aZWM-SJteiHmWAK1xCXp_zjabe_Vg'
  ];
  for (let i = 0; i < candidateIds.length; i++) {
    try {
      const file = DriveApp.getFileById(candidateIds[i]);
      const blob = file.getBlob();
      const mime = blob.getContentType() || 'image/png';
      const b64 = Utilities.base64Encode(blob.getBytes());
      if (b64 && b64.length > 0) {
        return `data:${mime};base64,${b64}`;
      }
    } catch (e) {}
  }
  return '';
}

function doGet(e) {
  const paramView = (e && e.parameter && (e.parameter.view || e.parameter.role || e.parameter.mode))
    ? String(e.parameter.view || e.parameter.role || e.parameter.mode).toLowerCase()
    : 'applicant';

  if (paramView === 'admin') {
    const adminTpl = HtmlService.createTemplateFromFile('dlg_admin');
    adminTpl.adminMode = 'webapp';
    return adminTpl.evaluate()
      .setTitle('先行応募 管理者ワークベンチ')
      .addMetaTag('viewport', 'width=device-width, initial-scale=1')
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
  }

  const tpl = HtmlService.createTemplateFromFile('web_index');
  tpl.appTitle = Config.APP_TITLE;
  tpl.branding = Config.BRANDING;
  tpl.forcedView = paramView;
  tpl.logoDataUrl = getLogoDataUrlFromDrive();
  return tpl.evaluate()
    .setTitle(Config.APP_TITLE)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1, maximum-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function api_getPublicBootstrap() {
  const ctx = SvcSlots.getCurrentContext();
  const authEpoch = PropertiesService.getScriptProperties().getProperty('CAPS_AUTH_SESSION_EPOCH_V1') || 'init';
  return {
    ok: true,
    appTitle: Config.APP_TITLE,
    branding: Config.BRANDING,
    period: ctx.period,
    publishScope: ctx.publishScope,
    authEpoch,
    deadline: ctx.deadline,
    manualStop: ctx.manualStop,
    stopAccept: ctx.stopAccept,
    monthlyLimit: ctx.monthlyLimit,
    rules: {
      prefOrder: Config.RULES.PREF_ORDER,
      accessFallbackUrl: Config.DEFAULT_URLS.ACCESS_FALLBACK
    }
  };
}

function api_login(licenseNo, clientToken) {
  try {
    return SvcAuth.loginWithLicenseNo(licenseNo, clientToken);
  } catch (err) {
    return { ok: false, message: err.message || '認証処理中にエラーが発生しました。' };
  }
}

function api_confirmDoctorEmail(sessionToken, clientToken, email) {
  try {
    return SvcAuth.confirmOrUpdateEmail(sessionToken, clientToken, email);
  } catch (err) {
    return { ok: false, message: err.message || 'メールアドレス更新中にエラーが発生しました。' };
  }
}

function api_getDoctorPortalData(sessionToken, clientToken) {
  try {
    const doctor = SvcAuth.verifySession(sessionToken, clientToken);
    const slotRes = SvcSlots.getSlotsForDoctor(doctor.area, doctor.dept);
    const workdayProfile = SvcDoctorWorkdayGuard.getDoctorWorkdayProfile(
      doctor.licenseNo,
      slotRes.period,
      slotRes.holidayMap
    );
    const guardedCards = SvcDoctorWorkdayGuard.applyToCandidateCards(slotRes.cards, workdayProfile);
    const myPage = SvcEntry.buildMyPageData(doctor, undefined, workdayProfile);

    return {
      ok: true,
      doctor: {
        licenseNo: doctor.licenseNo,
        name: doctor.name,
        area: doctor.area,
        dept: doctor.dept,
        email: doctor.email,
        empType: workdayProfile.empType,
        isFullTime: workdayProfile.isFullTime,
        isPartTime: workdayProfile.isPartTime,
        isExistingWorker: workdayProfile.isExistingWorker,
        showWage: workdayProfile.showWage
      },
      doctorWorkdayProfile: workdayProfile,
      period: slotRes.period,
      publishScope: slotRes.publishScope,
      deadline: slotRes.deadline,
      manualStop: slotRes.manualStop,
      stopAccept: slotRes.stopAccept,
      monthlyLimit: workdayProfile.isFullTime ? null : slotRes.monthlyLimit,
      builtAt: slotRes.builtAt,
      holidayMap: slotRes.holidayMap,
      cards: guardedCards,
      myPage
    };
  } catch (err) {
    return { ok: false, sessionExpired: true, message: err.message || 'データの取得に失敗しました。' };
  }
}

function api_getWageOverviewData(sessionToken, clientToken) {
  try {
    const doctor = SvcAuth.verifySession(sessionToken, clientToken);
    const ctx = SvcSlots.getCurrentContext();
    const prof = SvcDoctorWorkdayGuard.getDoctorWorkdayProfile(doctor.licenseNo, ctx.period);
    if (prof && (prof.isFullTime || prof.showWage === false)) {
      return { ok: false, forbiddenForFullTime: true, cards: [], message: '常勤医師さまは時給表示の対象外です。' };
    }

    let payload = null;
    if (typeof CacheService !== 'undefined') {
      const cache = CacheService.getScriptCache();
      const metaRaw = cache.get('SLOTS_CACHE_META_V1');
      if (metaRaw) {
        const meta = JSON.parse(metaRaw);
        const keys = [];
        for (let i = 0; i < meta.chunkCount; i++) keys.push(`SLOTS_CACHE_CHUNK_V1_${i}`);
        const got = cache.getAll(keys);
        let joined = '';
        for (let i = 0; i < meta.chunkCount; i++) {
          if (got[`SLOTS_CACHE_CHUNK_V1_${i}`] === undefined || got[`SLOTS_CACHE_CHUNK_V1_${i}`] === null) {
            joined = '';
            break;
          }
          joined += got[`SLOTS_CACHE_CHUNK_V1_${i}`];
        }
        if (joined) payload = JSON.parse(joined);
      }
    }
    const allCards = (payload && Array.isArray(payload.cards)) ? payload.cards : [];
    const slimCards = allCards.map(c => ({
      area: c.area || '',
      pref: c.pref || '',
      baseKey: c.baseKey || '',
      canonical: c.canonical || '',
      displayName: c.displayName || c.canonical || '',
      dept: c.dept || '',
      minHourlyWage: c.minHourlyWage,
      maxHourlyWage: c.maxHourlyWage,
      hourlyWage: c.hourlyWage,
      maxDailyWage: c.maxDailyWage,
      hourlyLabel: c.hourlyLabel || '',
      showWage: c.showWage
    }));
    return {
      ok: true,
      periodLabel: ctx.period ? ctx.period.periodLabel : '',
      cards: slimCards
    };
  } catch (err) {
    return { ok: false, message: err.message || '時給データの取得に失敗しました。' };
  }
}

function api_geocodeOrigin(sessionToken, clientToken, queryText) {
  try {
    SvcAuth.verifySession(sessionToken, clientToken);
    const loc = SvcSlots.geocodeTransientQuery(queryText);
    return { ok: true, origin: loc };
  } catch (err) {
    return { ok: false, message: err.message || '位置情報の取得に失敗しました。' };
  }
}

function api_submitEntries(sessionToken, clientToken, cartItems, overtimeConsented, selectedExceptionMonths) {
  try {
    return SvcEntry.submitCartEntries(
      sessionToken,
      clientToken,
      cartItems,
      Boolean(overtimeConsented),
      Array.isArray(selectedExceptionMonths) ? selectedExceptionMonths : []
    );
  } catch (err) {
    return { ok: false, message: err.message || '応募送信中にエラーが発生しました。' };
  }
}

function api_withdrawEntries(sessionToken, clientToken, entryIds, comment) {
  try {
    return SvcEntry.withdrawEntries(sessionToken, clientToken, entryIds, comment);
  } catch (err) {
    return { ok: false, message: err.message || '取り下げ処理中にエラーが発生しました。' };
  }
}

function api_withdrawEntry(sessionToken, clientToken, entryId, comment) {
  try {
    return SvcEntry.withdrawEntry(sessionToken, clientToken, entryId, comment);
  } catch (err) {
    return { ok: false, message: err.message || '取り下げ処理中にエラーが発生しました。' };
  }
}