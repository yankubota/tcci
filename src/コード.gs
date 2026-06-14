/**
 * ============================================================
 * 小規模事業者持続化補助金 申請書自動生成システム
 * 2026年版（令和8年度対応）
 * ------------------------------------------------------------
 * 変更点（2026年版）:
 *  - Geminiモデルを gemini-2.5-flash に更新（1.5系は提供終了のため）
 *  - APIキーをScript Properties管理に変更（直書き廃止・漏洩対策）
 *  - 年度・年号(令和8年度/2026)をCONFIGで一元管理
 *  - AIプロンプトを様式2の公式構成に沿って大幅改善
 *  - 生成ドキュメントを見出し/太字/箇条書きで整形出力
 *  - 通知メールをHTML化
 *  ※フォームの45項目は従来どおり（変更なし）
 * ============================================================
 */

const CONFIG = {
  // APIキーは「プロジェクトの設定 → スクリプト プロパティ」に GEMINI_API_KEY として登録してください。
  // 未登録の場合のみ下の直書き値が使われます（本番では空のままを推奨）。
  geminiApiKey: PropertiesService.getScriptProperties().getProperty('GEMINI_API_KEY') || '',
  geminiModel: 'gemini-2.5-flash', // 2026年時点の標準モデル
  chamberName: '土浦商工会議所',
  departmentName: '経営支援課',
  senderEmail: 'info@bansoo.co.jp',
  senderName: '土浦商工会議所 経営支援課',
  staffEmails: ['info@bansoo.co.jp'],
  staffEmailSubject: '【新規回答・計画書生成完了】補助金ヒアリングシート',
  applicantEmailSubject: '【土浦商工会議所】ヒアリングシートのご回答ありがとうございます',
  outputFolderId: '', // 生成物の保存先フォルダID（空ならマイドライブ直下）

  // ▼ 年度・年号（2026年版）
  fiscalYear: '2026',
  eraYear: '令和8年度',
  roundLabel: '', // 例: '第18回' 公募回が分かれば設定（空でも可）

  successPatterns: `1.数値目標 2.因果関係 3.強みの活用 4.市場分析 5.スケジュール 6.費用対効果`
};

// ============================================================
// 1. セットアップ（一度だけ実行）
// ============================================================

function createFormAndSetup() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();

  // 既存のフォームがある場合は作成をスキップする安全策
  const existingFormUrl = ss.getFormUrl();
  if (existingFormUrl) {
    const check = Browser.msgBox("確認", "既にフォームが連携されています。新しく作り直しますか？", Browser.Buttons.YES_NO);
    if (check == "no") return;
  }

  const form = createHearingForm();
  form.setDestination(FormApp.DestinationType.SPREADSHEET, ss.getId());
  setupFormSubmitTrigger(form);

  const message = `セットアップが完了しました！\n\n回答用URL:\n${form.getPublishedUrl()}`;
  Logger.log(message);
  Logger.log('アラート表示をスキップしました（セットアップ自体は成功しています）');
}

// ============================================================
// 2. フォーム送信時の処理（AI生成）
// ============================================================

function onFormSubmit(e) {
  try {
    const answers = {};
    e.response.getItemResponses().forEach(item => {
      answers[item.getItem().getTitle()] = item.getResponse();
    });

    const applicantEmail = answers['Q44. ご連絡先（メールアドレス）'] || '';
    const applicantName = answers['Q1. 事業者名（屋号または法人名）'] || '事業者様';

    // AIで計画書を生成
    const prompt = buildPrompt(answers);
    const content = callGeminiApi(prompt);

    // ドキュメント保存（整形あり）
    const doc = createPlanDocument(applicantName, content);
    const docUrl = doc.getUrl();

    // 通知送信
    sendStaffNotificationEmail(applicantName, docUrl);
    if (applicantEmail) sendApplicantConfirmationEmail(applicantEmail, applicantName);

  } catch (error) {
    Logger.log('エラー発生: ' + error.toString());
    GmailApp.sendEmail(CONFIG.staffEmails[0], '【システムエラー】', error.toString());
  }
}

// ============================================================
// 3. API連携・プロンプト（精度向上版）
// ============================================================

function callGeminiApi(prompt) {
  if (!CONFIG.geminiApiKey) {
    throw new Error('Gemini APIキーが未設定です。スクリプトプロパティ GEMINI_API_KEY を設定してください。');
  }
  const url = `https://generativelanguage.googleapis.com/v1beta/models/${CONFIG.geminiModel}:generateContent?key=${CONFIG.geminiApiKey}`;
  const payload = {
    contents: [{ parts: [{ text: prompt }] }],
    generationConfig: { temperature: 0.7, maxOutputTokens: 8192 }
  };

  const response = UrlFetchApp.fetch(url, {
    method: 'post',
    contentType: 'application/json',
    payload: JSON.stringify(payload),
    muteHttpExceptions: true
  });

  if (response.getResponseCode() !== 200) {
    throw new Error('API通信エラー: ' + response.getContentText());
  }
  const json = JSON.parse(response.getContentText());
  if (!json.candidates || !json.candidates[0]) {
    throw new Error('AI応答が空でした: ' + response.getContentText());
  }
  return json.candidates[0].content.parts[0].text;
}

function buildPrompt(answers) {
  const yearLabel = `${CONFIG.eraYear}（${CONFIG.fiscalYear}年）`;
  const round = CONFIG.roundLabel ? `${CONFIG.roundLabel}公募` : '直近の公募回';

  return `あなたは小規模事業者持続化補助金の採択支援を専門とする経営コンサルタントです。
${yearLabel}の${round}の公募要領に準拠し、審査員に響く「経営計画書 兼 補助事業計画書（様式2）」のドラフトを作成してください。

【ヒアリング回答（事実情報）】
${JSON.stringify(answers, null, 2)}

【厳守する出力構成（この見出しのとおり、Markdownで出力）】
# 経営計画
## 1. 企業概要
（事業内容・沿革・売上規模・商圏・主力商品/サービスを簡潔に。回答Q1〜Q9を活用）
## 2. 顧客ニーズと市場の動向
（顧客層・年齢層・市場動向・ニーズ変化を、数値や根拠を添えて。Q10〜Q16を活用）
## 3. 自社や自社の提供する商品・サービスの強み
（競合比較に基づく差別化要因。Q17〜Q19を活用し、強みを具体的に言語化）
## 4. 経営方針・目標と今後のプラン
（3年後の目標を数値目標として明示し、課題→打ち手→効果の因果を示す。Q20〜Q23を活用）

# 補助事業計画
## 1. 補助事業名（30文字以内）
（取組内容が一目で分かる事業名）
## 2. 販路開拓等（生産性向上）の取組内容
（経営計画の「経営方針・目標」と整合させ、What/Why/Howを具体化。Q24〜Q30を活用。経費は費目と概算金額を箇条書き）
## 3. 業務効率化（生産性向上）の取組内容
（Q31〜Q32。取り組む場合のみ記載。なければ「該当なし」と明記）
## 4. 補助事業の効果
（売上・客数・客単価などの数値で、補助事業前後の変化を試算。費用対効果に言及）

# 加点・補足
（Q33〜Q42のうち該当する加点項目（経営力向上計画・賃金引上げ・事業承継・創業・過疎地域・災害・事業継続力強化計画・過去採択など）を、加点要素として自然に織り込み・整理）

【作成ルール】
・回答に書かれた事実のみを根拠にすること。記載がない数値や固有名詞を創作しないこと。
・情報が不足し記入できない箇所は、推測で埋めず【要確認：◯◯】と明示すること。
・可能な限り定量的に（％・円・人・件数など）。因果関係（課題→施策→効果）を一貫させること。
・「${CONFIG.successPatterns}」の観点を反映すること。
・誇張・断定しすぎず、審査員が読みやすい簡潔で論理的な日本語にすること。`;
}

// ============================================================
// 4. 各種補助関数（トリガー・フォーム・ドキュメント）
// ============================================================

function setupFormSubmitTrigger(form) {
  ScriptApp.getProjectTriggers().forEach(t => {
    if (t.getHandlerFunction() === 'onFormSubmit') ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger('onFormSubmit').forForm(form).onFormSubmit().create();
}

/**
 * 生成テキスト（Markdown風）を見出し・太字・箇条書きで整形してドキュメント化
 */
function createPlanDocument(name, content) {
  const dateStr = Utilities.formatDate(new Date(), "JST", "yyyyMMdd");
  const doc = DocumentApp.create(`【ドラフト】${name}_様式2_${CONFIG.fiscalYear}_${dateStr}`);
  const body = doc.getBody();
  body.clear();

  // ヘッダー（事業者名・年度）
  const header = body.appendParagraph(`${name}　様　経営計画書 兼 補助事業計画書（様式2）ドラフト`);
  header.setHeading(DocumentApp.ParagraphHeading.TITLE);
  const sub = body.appendParagraph(`${CONFIG.eraYear}　${CONFIG.chamberName} ${CONFIG.departmentName}　作成日：${Utilities.formatDate(new Date(), "JST", "yyyy/MM/dd")}`);
  sub.setForegroundColor('#666666');

  renderMarkdownToBody(body, content);

  doc.saveAndClose();

  // 保存先フォルダが指定されていれば移動
  if (CONFIG.outputFolderId) {
    try {
      const file = DriveApp.getFileById(doc.getId());
      DriveApp.getFolderById(CONFIG.outputFolderId).addFile(file);
      DriveApp.getRootFolder().removeFile(file);
    } catch (err) {
      Logger.log('フォルダ移動スキップ: ' + err);
    }
  }
  return doc;
}

/**
 * 簡易Markdownレンダラー（# 見出し / - 箇条書き / **太字**）
 */
function renderMarkdownToBody(body, content) {
  const lines = String(content).replace(/\r/g, '').split('\n');
  lines.forEach(raw => {
    const line = raw.replace(/\s+$/,'');
    if (line.trim() === '') { return; }

    let para;
    if (/^#\s+/.test(line)) {
      para = body.appendParagraph(line.replace(/^#\s+/, ''));
      para.setHeading(DocumentApp.ParagraphHeading.HEADING1);
    } else if (/^##\s+/.test(line)) {
      para = body.appendParagraph(line.replace(/^##\s+/, ''));
      para.setHeading(DocumentApp.ParagraphHeading.HEADING2);
    } else if (/^###\s+/.test(line)) {
      para = body.appendParagraph(line.replace(/^###\s+/, ''));
      para.setHeading(DocumentApp.ParagraphHeading.HEADING3);
    } else if (/^[-・*]\s+/.test(line)) {
      const item = body.appendListItem(stripBold(line.replace(/^[-・*]\s+/, '')));
      item.setGlyphType(DocumentApp.GlyphType.BULLET);
      applyBold(item, line.replace(/^[-・*]\s+/, ''));
      return;
    } else {
      para = body.appendParagraph(stripBold(line));
      para.setHeading(DocumentApp.ParagraphHeading.NORMAL);
      applyBold(para, line);
      return;
    }
    // 見出し内の**は除去
    para.setText(stripBold(para.getText()));
  });
}

function stripBold(text) {
  return text.replace(/\*\*(.+?)\*\*/g, '$1');
}

/**
 * 段落内の **...** を太字に変換
 */
function applyBold(element, originalLine) {
  const plain = stripBold(originalLine);
  element.setText(plain);
  const textObj = element.editAsText ? element.editAsText() : element.asText();
  const regex = /\*\*(.+?)\*\*/g;
  let match, offset = 0;
  // originalLine上のマッチ位置を、**除去後のオフセットに変換して太字化
  let consumed = 0; // 除去済みの「**」文字数
  while ((match = regex.exec(originalLine)) !== null) {
    const startInPlain = match.index - consumed;
    const innerLen = match[1].length;
    const endInPlain = startInPlain + innerLen - 1;
    try { textObj.setBold(startInPlain, endInPlain, true); } catch (e) {}
    consumed += 4; // 取り除いた "**" x2 = 4文字
  }
}

function sendStaffNotificationEmail(name, url) {
  const html = `
    <div style="font-family:sans-serif;line-height:1.7;color:#333;">
      <p><strong>${name}</strong> 様の計画書ドラフト（様式2）が生成されました。</p>
      <p><a href="${url}" style="display:inline-block;padding:10px 16px;background:#1a73e8;color:#fff;text-decoration:none;border-radius:6px;">ドラフトを開く</a></p>
      <p style="color:#888;font-size:12px;">${CONFIG.eraYear}　${CONFIG.chamberName} ${CONFIG.departmentName}</p>
    </div>`;
  GmailApp.sendEmail(CONFIG.staffEmails.join(','), CONFIG.staffEmailSubject,
    `${name}様の計画書ドラフトが完成しました。\nURL: ${url}`,
    { htmlBody: html, name: CONFIG.senderName });
}

function sendApplicantConfirmationEmail(email, name) {
  const html = `
    <div style="font-family:sans-serif;line-height:1.7;color:#333;">
      <p>${name} 様</p>
      <p>この度は${CONFIG.chamberName}のヒアリングシートにご回答いただき、誠にありがとうございます。</p>
      <p>担当者が内容を確認のうえ、改めてご連絡いたします。</p>
      <p style="color:#888;font-size:12px;">${CONFIG.eraYear}<br>${CONFIG.senderName}</p>
    </div>`;
  GmailApp.sendEmail(email, CONFIG.applicantEmailSubject,
    `${name}様、ご回答ありがとうございます。`,
    { htmlBody: html, name: CONFIG.senderName });
}

/**
 * フォーム構築（全45問・項目は従来どおり）
 */
function createHearingForm() {
  const form = FormApp.create('【持続化補助金】AI申請書作成ヒアリングシート');
  form.setDescription(`${CONFIG.eraYear}　小規模事業者持続化補助金の申請に向けたヒアリングシートです。\nご回答いただいた内容をもとに、経営計画書（様式2）のドラフトをAIが自動作成します。`);

  // 基本情報
  form.addSectionHeaderItem().setTitle('セクション1：基本情報');
  form.addTextItem().setTitle('Q1. 事業者名（屋号または法人名）').setRequired(true);
  form.addTextItem().setTitle('Q2. 代表者氏名').setRequired(true);
  form.addListItem().setTitle('Q3. 業種').setChoiceValues(['製造業', '建設業', '小売業', '飲食業', 'サービス業', 'その他']);
  form.addParagraphTextItem().setTitle('Q4. 具体的な事業内容').setRequired(true);
  form.addTextItem().setTitle('Q5. 創業年（西暦）');
  form.addTextItem().setTitle('Q6. 従業員数（役員・パート含む）');
  form.addListItem().setTitle('Q7. 直近期の年間売上高（概算）').setChoiceValues(['500万未満', '500-1000万', '1000-3000万', '3000万以上']);
  form.addTextItem().setTitle('Q8. 主な商圏（営業エリア）');

  // 事業の現状
  form.addSectionHeaderItem().setTitle('セクション2：事業の現状');
  form.addParagraphTextItem().setTitle('Q9. 主力の商品・サービス（3つまで）');
  form.addCheckboxItem().setTitle('Q10. 主なお客様の層').setChoiceValues(['個人', '法人', '官公庁', 'その他']);
  form.addListItem().setTitle('Q11. お客様の年齢層').setChoiceValues(['20代以下', '30-40代', '50-60代', '70代以上']);
  form.addCheckboxItem().setTitle('Q12. 現在の集客・販売方法').setChoiceValues(['店舗', 'チラシ', 'HP/SNS', '紹介', 'その他']);
  form.addListItem().setTitle('Q13. 売上の傾向（直近3年）').setChoiceValues(['増加', '横ばい', '減少']);
  form.addParagraphTextItem().setTitle('Q14. 売上が増減している理由');

  // 市場動向
  form.addSectionHeaderItem().setTitle('セクション3：市場環境・競合');
  form.addListItem().setTitle('Q15. 業界全体の市場動向').setChoiceValues(['拡大', '横ばい', '縮小']);
  form.addParagraphTextItem().setTitle('Q16. 顧客ニーズの変化');
  form.addParagraphTextItem().setTitle('Q17. 主な競合他社の特徴');
  form.addParagraphTextItem().setTitle('Q18. 競合と比べた自社の弱み');
  form.addParagraphTextItem().setTitle('Q19. 競合と比べた自社の強み');

  // 経営課題
  form.addSectionHeaderItem().setTitle('セクション4：経営課題と目標');
  form.addCheckboxItem().setTitle('Q20. 現在の経営課題').setChoiceValues(['売上減少', '新規獲得', '人手不足', '設備老朽化', 'IT化遅れ', 'その他']);
  form.addParagraphTextItem().setTitle('Q21. 課題の具体的な状況');
  form.addParagraphTextItem().setTitle('Q22. 3年後の目標');
  form.addParagraphTextItem().setTitle('Q23. 目標達成のために取り組みたいこと');

  // 補助事業計画
  form.addSectionHeaderItem().setTitle('セクション5：補助事業の計画');
  form.addParagraphTextItem().setTitle('Q24. 今回実施したい取り組みの概要').setRequired(true);
  form.addParagraphTextItem().setTitle('Q25. 取り組みで解決したい課題');
  form.addParagraphTextItem().setTitle('Q26. 取り組みで期待する効果');
  form.addCheckboxItem().setTitle('Q27. 想定している経費の内訳').setChoiceValues(['機械装置', '広報費', '展示会', '開発費', '外注費', 'その他']);
  form.addParagraphTextItem().setTitle('Q28. 購入予定の設備名と金額');
  form.addListItem().setTitle('Q29. 補助金希望額（税抜）').setChoiceValues(['-50万', '50-100万', '100-150万', '200万以上']);
  form.addTextItem().setTitle('Q30. 補助事業の実施時期');

  // 業務効率化
  form.addSectionHeaderItem().setTitle('セクション6：業務効率化');
  form.addListItem().setTitle('Q31. 業務効率化にも取り組みますか？').setChoiceValues(['はい', 'いいえ', '検討中']);
  form.addParagraphTextItem().setTitle('Q32. 内容');

  // 加点項目
  form.addSectionHeaderItem().setTitle('セクション7：加点項目の確認');
  form.addListItem().setTitle('Q33. 経営力向上計画の認定').setChoiceValues(['済', '予定', 'なし']);
  form.addListItem().setTitle('Q34. 事業承継の予定').setChoiceValues(['済', '予定', 'なし']);
  form.addListItem().setTitle('Q35. 創業5年以内か').setChoiceValues(['はい', 'いいえ']);
  form.addListItem().setTitle('Q36. 賃金引上げ計画').setChoiceValues(['あり', 'なし']);
  form.addListItem().setTitle('Q37. 過疎地域か').setChoiceValues(['はい', 'いいえ']);
  form.addListItem().setTitle('Q38. 災害被害か').setChoiceValues(['はい', 'いいえ']);
  form.addListItem().setTitle('Q39. 事業継続力強化計画').setChoiceValues(['済', '予定', 'なし']);

  // 連絡先
  form.addSectionHeaderItem().setTitle('セクション8：補足・連絡先');
  form.addListItem().setTitle('Q40. 過去の採択実績').setChoiceValues(['あり', 'なし']);
  form.addParagraphTextItem().setTitle('Q41. 過去の申請内容');
  form.addParagraphTextItem().setTitle('Q42. その他相談事項');
  form.addTextItem().setTitle('Q43. 電話番号').setRequired(true);
  form.addTextItem().setTitle('Q44. ご連絡先（メールアドレス）').setRequired(true);
  form.addListItem().setTitle('Q45. 希望連絡方法').setChoiceValues(['電話', 'メール', 'どちらでも可']);

  return form;
}

// ============================================================
// 5. 動作テスト用
// ============================================================

// APIキーをスクリプトプロパティに保存するヘルパー（値を入れて一度だけ実行）
function setApiKey() {
  const KEY = ''; // ここに新しいGemini APIキーを貼り、実行後はコードから消してください
  if (!KEY) { Logger.log('KEY が空です'); return; }
  PropertiesService.getScriptProperties().setProperty('GEMINI_API_KEY', KEY);
  Logger.log('GEMINI_API_KEY を保存しました');
}

// Gemini接続テスト
function testGemini() {
  const text = callGeminiApi('「接続テスト成功」とだけ返答してください。');
  Logger.log(text);
}
