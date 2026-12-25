/**
 * 役割: システム全体の共通ルール・定数・初期URL・ブランド設定・動的列検索辞書の定義
 * 依存するファイル: なし
 */
const Config = Object.freeze({
  APP_TITLE: '先行応募エントリーシステム',

  BRANDING: Object.freeze({
    PRIMARY: '#D9044B',
    PRIMARY_DARK: '#A80038',
    PRIMARY_SOFT: '#FDE8F0',
    ACCENT_BAR: '#D9044B',
    FAVICON_FILE_ID: '1nbCfWbK5GAZuBSUtYBLnAxhdzJrqYAqG',
    FAVICON_URL: 'https://drive.google.com/uc?export=view&id=1nbCfWbK5GAZuBSUtYBLnAxhdzJrqYAqG',
    LOGO_SRC: 'https://drive.google.com/uc?export=view&id=1nbCfWbK5GAZuBSUtYBLnAxhdzJrqYAqG',
    LOGO_ALT: 'CAPS キャップスクリニック ロゴ'
  }),

  RULES: Object.freeze({
    OPEN_HOUR: 9,
    CLOSE_HOUR_DEFAULT: 21,
    CLOSE_HOUR_EARLY: 20,
    EARLY_CLOSE_BASES: ['北葛西'],
    BREAK_START: 13,
    BREAK_END: 15,
    EXCLUDED_BASES: ['MQC', '院外勤務', '院外', '外部勤務', '本部', '事務局', '研修'],
    DUAL_DEPT_BASES: ['北葛西', '亀有'],
    AREAS: ['関東', '関西'],
    DEPARTMENTS: ['小児科', '内科'],
    AGENCIES: ['', 'エムスリー', '民間医局'],
    M3_AGENCY_NAME: 'エムスリー',
    MINKAN_AGENCY_NAME: '民間医局',
    M3_SPOT_EMAIL: 'career_spot@m3career.com',
    MINKAN_KANTO_EMAIL: 'cc-hkt@medical-principle.co.jp',
    MINKAN_KANSAI_EMAIL: 'cc-onw@medical-principle.co.jp',
    AGENCY_FROM_EMAIL: 'dr.saiyo@mnys.jp',
    AGENCY_CC_EMAIL: 'dr.saiyo@mnys.jp',
    FIXED_CC_EMAIL: 'doctor-support@caps365.jp',
    MONTHLY_LIMIT_HOURS: 80,
    AUTH_MAX_FAILS: 5,
    AUTH_LOCK_MINUTES: 30,
    GLOBAL_FAIL_LIMIT_PER_MIN: 20,
    PROVISIONAL_WAGE_REF: Object.freeze({ '関東': 20000, '関西': 18000 }),
    GROUP_TO_PREF: Object.freeze({
      '関東第一': '東京', '関東第二': '東京',
      '神奈川': '神奈川', '埼玉': '埼玉', '千葉': '千葉', '茨城': '茨城',
      '大阪': '大阪'
    }),
    PREF_ORDER: ['東京', '神奈川', '埼玉', '千葉', '茨城', '大阪'],
    TIME_PATTERNS_DEFAULT: Object.freeze([
      { id: 'am',     label: '午前 9-13',       start: 9,  end: 13 },
      { id: 'pm',     label: '午後 15-18',      start: 15, end: 18 },
      { id: 'night',  label: '夜間 18-21',      start: 18, end: 21 },
      { id: 'am_pm',  label: '午前＋午後 9-18', start: 9,  end: 18 },
      { id: 'pm_nt',  label: '午後＋夜間 15-21', start: 15, end: 21 },
      { id: 'allday', label: '終日 9-21',       start: 9,  end: 21 }
    ]),
    TIME_PATTERNS_EARLY: Object.freeze([
      { id: 'am',     label: '午前 9-13',       start: 9,  end: 13 },
      { id: 'pm',     label: '午後 15-18',      start: 15, end: 18 },
      { id: 'eve_nt', label: '夕方〜夜 17-20',  start: 17, end: 20 },
      { id: 'night',  label: '夜間 18-20',      start: 18, end: 20 },
      { id: 'am_pm',  label: '午前＋午後 9-18', start: 9,  end: 18 },
      { id: 'pm_nt',  label: '午後＋夜間 15-20', start: 15, end: 20 },
      { id: 'allday', label: '終日 9-20',       start: 9,  end: 20 }
    ])
  }),

  DEFAULT_URLS: Object.freeze({
    BASE_MASTER:   'https://docs.google.com/spreadsheets/d/14RbsDcv0nXfEwweki8-9cK3lQUg1XUuhozLNF9u2qAs/edit',
    WAGE_MASTER:   'https://docs.google.com/spreadsheets/d/14RbsDcv0nXfEwweki8-9cK3lQUg1XUuhozLNF9u2qAs/edit',
    DOCTOR_INFO:   'https://docs.google.com/spreadsheets/d/1aEjphEv_63SeWQmwiOy9sx7IrMfawU01sHbKd_Ki4iA/edit',
    MIGRATION_2027:'https://docs.google.com/spreadsheets/d/13PlAElj8SODdBNME28TIDpifxG0oxS3wAnKIsFTa53k/edit',
    DOCTOR_MASTER: 'https://docs.google.com/spreadsheets/d/1-Ss0Zo1TZkl01d208_zVpG9DSLWOwLh7DntsvvK81Fc/edit',
    CLOSED_DAYS:   'https://docs.google.com/spreadsheets/d/1cbeXWojsxNMhQUo1c6VflF5hLUJUyfuOXCFbGP5jJEA/edit?gid=1223503167#gid=1223503167',
    ACCESS_MASTER: 'https://docs.google.com/spreadsheets/d/1sKAo07c9xwk6oR2rb-Z_uCi8cindAtpQPYACxlnVwtU/edit#gid=634605849',
    HOLIDAY_CSV:   'https://www8.cao.go.jp/chosei/shukujitsu/syukujitsu.csv',
    ACCESS_FALLBACK: 'https://sites.google.com/view/caps365doctors/access',
    CAPS_MAIL_API: ''
  }),

  SHEETS: Object.freeze({
    SETTINGS:   '設定',
    INVITED:    '招待医師',
    ENTRIES:    '希望集約',
    MONTHLY:    '月間集計',
    ACCESS:     '拠点アクセス',
    STAFF:      '担当者',
    HOLIDAYS:   '祝日',
    COORDS:     '拠点座標',
    ERRORS:     '解析エラー',
    LOGS:       'アクセスログ',
    EXCLUSIONS: '募集除外設定'
  }),

  SETTING_KEYS: Object.freeze({
    TARGET_YEAR:            '対象年度（空欄で自動判定）',
    TARGET_TERM:            '対象期（自動／上期／下期）',
    PUBLISH_SCOPE:          '公開対象エリア（すべて／関西／関東）',
    FORCE_OPEN:             '期間外テスト公開（ONで公開期間外も閲覧可）',
    ENTRY_DEADLINE:         '回答期限（日時を過ぎると自動ロック）',
    ENTRY_DEADLINE_KANTO:   '回答期限_関東（日時を過ぎると自動ロック）',
    ENTRY_DEADLINE_KANSAI:  '回答期限_関西（日時を過ぎると自動ロック）',
    STOP_ACCEPT:            '受付停止（ONで新規送信を停止）',
    STOP_ACCEPT_KANTO:      '受付停止_関東（ONで関東のみ新規送信を停止）',
    STOP_ACCEPT_KANSAI:     '受付停止_関西（ONで関西のみ新規送信を停止）',
    SHOW_OVERLAP:           '被り表示（ONで医師画面に希望者あり表示）',
    MONTHLY_LIMIT:          '月間上限時間',
    PROV_WAGE_KANTO:        '仮時給_昨年度実績_関東（円）',
    PROV_WAGE_KANSAI:       '仮時給_昨年度実績_関西（円）',
    URL_BASE_MASTER:        'URL_拠点マスタ',
    URL_WAGE_MASTER:        'URL_時給マスタ',
    URL_DOCTOR_INFO:        'URL_医師情報ファイル',
    URL_DOCTOR_INFO_KANTO:  'URL_医師情報ファイル_関東',
    URL_DOCTOR_INFO_KANSAI: 'URL_医師情報ファイル_関西',
    URL_DOCTOR_MASTER:      'URL_医師マスタ',
    URL_CLOSED_DAYS:        'URL_未充足報告シート（休館日）',
    URL_ACCESS_MASTER:      'URL_外部アクセスシート（任意）',
    URL_CAPS_MAIL_API:      'URL_CAPSメール送信API',
    MAIL_SUBJECT:           'メール件名テンプレート',
    MAIL_BODY:              'メール本文テンプレート'
  }),

  LOCAL_HEADERS: Object.freeze({
    SETTINGS: ['項目', '設定値', '説明'],
    INVITED:  ['医籍番号', '氏名', 'エリア', '診療科', 'メールアドレス', '招待日', '有効', '所属元', '案内送信状態'],
    ENTRIES:  [
      '明細ID', '受付ID', '送信日時', '医籍番号', '氏名', 'メールアドレス',
      'エリア', '拠点', '診療科', '日付', '曜日', '開始', '終了', '時間',
      '日給', '時給内訳', '仮時給フラグ', 'ステータス', '被りフラグ',
      '当月確定累計', 'メール状態', 'メール日時', '下書きID', '担当者',
      '紹介会社メール状態', '紹介会社メール日時'
    ],
    MONTHLY:  ['医籍番号', '氏名', 'エリア', '診療科', '対象月', '確定時間', '審査中時間', '残り時間', '80h超過'],
    ACCESS:   ['正規拠点名', '読み仮名', 'アクセスURL', '備考'],
    STAFF:    ['担当者名', '有効'],
    HOLIDAYS: ['日付', '祝日名', '更新日時'],
    COORDS:   ['正規拠点名', '住所', '緯度', '経度', '更新日時'],
    ERRORS:   ['検出日時', '区分', '元シート', '対象名・行', '内容', '原文抜粋'],
    LOGS:     ['日時', '端末トークン', '医籍番号', '操作種別', '結果', '詳細'],
    EXCLUSIONS: [
      '除外ID', '有効', 'エリア', '拠点キー', '拠点', '診療科',
      '種別', '曜日', '対象週', '日区分', '対象月', '個別日付',
      '開始', '終了', '除外メモ', '更新日時', '更新者'
    ]
  }),

  EXTERNAL_SCHEMA: Object.freeze({
    BASE_MASTER: {
      sheetKeywords: ['拠点名', '拠点マスタ'],
      columns: {
        canonical: { match: ['正規記載', '正規拠点名'], required: true },
        group:     { match: ['拠点グループ', 'グループ'], required: true },
        dept:      { match: ['診療科', '科目'], required: true },
        area:      { match: ['エリア'], required: true },
        openDate:  { match: ['開院日'], required: true },
        clinicNo:  { match: ['クリニックNo', 'クリニックID', '拠点No'], required: false },
        address:   { match: ['住所', '所在地'], required: false }
      },
      prefixColumns: { variants: '表記揺れ' }
    },
    WAGE_MASTER: {
      columns: {
        clinicId: { match: ['クリニックID', 'クリニックNo', 'ID'], required: false },
        baseName: { match: ['拠点名', '正規記載', '拠点'], required: true },
        dept:     { match: ['科目', '診療科'], required: true },
        wdAm:     { match: ['平日_午前'], required: true },
        wdPm:     { match: ['平日_午後'], required: true },
        wdNt:     { match: ['平日_夜間'], required: true },
        satAm:    { match: ['土曜_午前'], required: true },
        satPm:    { match: ['土曜_午後'], required: true },
        satNt:    { match: ['土曜_夜間'], required: true },
        holAm:    { match: ['日祝_午前'], required: true },
        holPm:    { match: ['日祝_午後'], required: true },
        holNt:    { match: ['日祝_夜間'], required: true }
      }
    },
    DOCTOR_INFO: {
      columns: {
        licenseNo: { match: ['医籍番号', '医籍登録番号'], required: false },
        name:      { match: ['医師名', '氏名', '姓名'], exclude: ['カナ', 'シメイ'], required: true },
        joinDate:  { match: ['入職日'], required: false },
        leaveDate: { match: ['退職日'], required: false },
        dept:      { match: ['専門', '診療科', '科目'], required: true },
        note:      { match: ['勤務備考'], exclude: ['休憩あり', '2026のみ'], required: true }
      }
    },
    DOCTOR_MASTER: {
      sheetKeywords: ['医師マスタ'],
      columns: {
        licenseNo: { match: ['医籍登録番号', '医籍番号'], required: true },
        name:      { match: ['姓名', '氏名', '医師名'], exclude: ['セイメイ', 'カナ'], required: true },
        email:     { match: ['メールアドレス', 'メール', 'Email'], exclude: ['予備', '旧'], required: true },
        dept:      { match: ['診療科目', '専門', '診療科'], required: false }
      }
    },
    CLOSED_DAYS: {
      sheetKeywords: ['休館日', '休診日'],
      columns: {
        date:     { match: ['日付'], required: true },
        baseName: { match: ['拠点名', '拠点'], required: true },
        dept:     { match: ['診療科', '科目'], required: false },
        timeSlot: { match: ['時間', '時間帯'], required: true }
      }
    },
    ACCESS_MASTER: {
      sheetKeywords: ['拠点長氏名', 'アクセス'],
      columns: {
        baseName:  { match: ['拠点名', '拠点'], exclude: ['拠点長', 'グループ'], required: true },
        accessUrl: { match: ['CLアクセス', 'アクセスURL', 'アクセス'], required: true }
      }
    }
  }),

  DEFAULT_MAIL: Object.freeze({
    SUBJECT: '【{年度}年度{期}（{開始月}月〜{終了月}月）先行応募について】',
    BODY: [
      '{氏名}先生',
      '',
      '平素よりお世話になっております。',
      'ドクターサポート事務局でございます。',
      'この度は、{年度}年度{期}（{開始月}月〜{終了月}月）の先行応募のエントリーいただきありがとうございました。',
      '',
      '以下の日程において、ご応募の結果をご連絡いたします。',
      '',
      '{採用ブロック}',
      '{見送りブロック}',
      'ドクターサイトにて確定を順次させていただきます。',
      '反映されましたら自動メールが配信となります。',
      '',
      '※本メールは送信専用です。ご確認やお問い合わせにつきましては、',
      ' こちらに返信せず、ドクターサイトよりご連絡ください。',
      '',
      '引き続き何卒よろしくお願い申し上げます。',
      '',
      'ドクターサポート事務局 {担当者名}'
    ].join('\n')
  })
});