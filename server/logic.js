/*LOGIC {"v": "2026-12-18 13:43", "n": "Voucher: tiêu đề AI viết ngắn kiểu giảm 40K/159K"} */
/**
 * Phân bổ tiền đầu tháng — bản chạy trên Google Apps Script
 * Số liệu lưu trong chính file Google Sheets này:
 *   - Trang "data": mỗi dòng là 1 tháng, phần cài đặt, 1 danh sách nhắc việc (todo-due, todo-stmt)
 *     hoặc 1 ảnh sao kê thu nhỏ (img-...), thiết lập sổ chi tiêu (sp-cfg), dữ liệu tự học (sp-learn), giao dịch chi tiêu nửa tháng
 *     (tx-YYYY-MM-1 là ngày 1–15, -2 là 16–cuối tháng), dạng JSON. Không sửa tay trang này.
 *   - Trang "Tổng hợp": bảng tóm tắt từng tháng để xem nhanh, tự cập nhật mỗi lần lưu.
 *
 * Bản trang riêng (GitHub Pages, không có thông báo Google) gọi doPost kèm mã bí mật.
 *   1. Chạy hàm taoMaBiMat một lần, mở Nhật ký thực thi để chép mã.
 *   2. Deploy > New deployment > Web app, Execute as: Me, Who has access: Anyone. Chép link /exec.
 *   3. Mở trang riêng, nhập link và mã.
 * Người lạ mở link /exec không xem được gì: trang chỉ hiện cho chủ sở hữu, còn doPost cần đúng mã.
 */
const DATA_SHEET = 'data';
const SUMMARY_SHEET = 'Tổng hợp';
const SUMMARY_HEAD = ['Tháng', 'Ngày thống kê', 'Tiền đang có', 'Nợ thẻ', 'Tài sản ròng', 'Quỹ', 'Chi phí còn trả',
  'Dư trước phân bổ', 'Nạp quỹ', 'Mua CCQ', 'Còn lại sinh hoạt', 'Đã chốt'];
const KEY_RE = /^(settings|sp-cfg|sp-learn|vc|m\d{4}-\d{2}|todo-(due|stmt|promo)|img-[a-z0-9]{3,14}|tx-\d{4}-\d{2}-[12])$/;


/** Bảng lệnh mà app gọi qua doPost. Khóa bắt đầu bằng @ là hàm chạy từ trình soạn thảo hoặc bộ hẹn giờ, không gọi được từ app. */
function fnMap_() {
  return { loadAll: loadAll_, saveDoc: saveDoc_, deleteDoc: deleteDoc_, saveSummaries: saveSummaries_, appUrl: () => ScriptApp.getService().getUrl(), aiVoice: aiVoice_, aiShot: aiShot_, shotGet: shotGet_, aiStmt: aiStmt_, aiVoucher: aiVoucher_, aiTerms: aiTerms_, inbox: inboxAdd_, inboxTake: inboxTake_, inboxDone: inboxDone_,
    '@caiNhacSaoKe': caiNhacSaoKe, '@tatNhacSaoKe': tatNhacSaoKe, '@nhacSaoKe': nhacSaoKe, '@thuNhacLich': thuNhacLich, '@dongBoNhacViec': dongBoNhacViec, '@xemFileDuLieu': xemFileDuLieu };
}

/**
 * Hộp chờ nhập nhanh (Lối tắt Back Tap trên iPhone): mỗi câu gõ vào là 1 Script Property SPIN_<mã>.
 * Ghi rất nhanh, không dùng AI. App lấy câu (inboxTake), tự tách bằng bộ tách có sẵn, rồi xóa (inboxDone).
 */
function inboxAdd_(text) {
  text = String(text || '').trim().slice(0, 1000);
  if (!text) throw new Error('Chưa gõ nội dung');
  const now = new Date(), id = now.getTime().toString(36) + Math.random().toString(36).slice(2, 6);
  const d = Utilities.formatDate(now, 'Asia/Ho_Chi_Minh', 'yyyy-MM-dd');
  PropertiesService.getScriptProperties().setProperty('SPIN_' + id, JSON.stringify({ id: id, ts: now.getTime(), d: d, text: text }));
  return 'Đã lưu: ' + text.replace(/\s*\n\s*/g, ', ');
}
function inboxTake_() {
  const all = PropertiesService.getScriptProperties().getProperties(), out = [];
  Object.keys(all).forEach(k => { if (k.indexOf('SPIN_') === 0) { try { out.push(JSON.parse(all[k])); } catch (e) {} } });
  return out.sort((a, b) => a.ts - b.ts);
}
function inboxDone_(ids) {
  const p = PropertiesService.getScriptProperties();
  (Array.isArray(ids) ? ids : []).forEach(id => { if (/^[a-z0-9]{6,20}$/.test(String(id))) p.deleteProperty('SPIN_' + id); });
  return true;
}

/* Các hàm trang Apps Script gọi qua google.script.run: chỉ chủ sở hữu được dùng. */

/**
 * Nút mic: gửi đoạn ghi âm + hướng dẫn cho Gemini, trả về chữ (JSON các khoản chi) do Gemini viết.
 * Key Gemini lưu ở Cài đặt dự án > Thuộc tính tập lệnh, tên GEMINI_KEY (không để trong code).
 * Đổi model: thêm thuộc tính GEMINI_MODEL, ví dụ gemini-3.5-flash-lite (có thể ghi nhiều tên, cách nhau dấu phẩy).
 * Mặc định dùng model nhanh, tắt bớt phần suy nghĩ để trả lời nhanh; model chạy được sẽ được nhớ 6 giờ.
 */
/** AI nghe giọng nói: chạy AI được chọn trong app trước (pref = 'gemini' hoặc 'groq'), lỗi thì thử AI còn lại nếu có key. */
function aiVoice_(b64, mime, prompt, pref) {
  const props = PropertiesService.getScriptProperties();
  if (typeof b64 !== 'string' || !b64 || b64.length > 8000000) throw new Error('Đoạn ghi âm trống hoặc quá dài');
  const have = { gemini: !!props.getProperty('GEMINI_KEY'), groq: !!props.getProperty('GROQ_KEY') };
  const order = (pref === 'groq' ? ['groq', 'gemini'] : ['gemini', 'groq']).filter(x => have[x]);
  if (!order.length) throw new Error('Chưa có key AI. Thêm GEMINI_KEY hoặc GROQ_KEY trong Thuộc tính tập lệnh của Apps Script.');
  const errs = [];
  if (pref === 'groq' && !have.groq) errs.push('Groq: chưa có GROQ_KEY trong Thuộc tính tập lệnh.');
  for (let i = 0; i < order.length; i++) {
    try { return order[i] === 'groq' ? groqVoice_(b64, mime, prompt) : geminiVoice_(b64, mime, prompt); }
    catch (e) { errs.push((order[i] === 'groq' ? 'Groq: ' : 'Gemini: ') + String((e && e.message) || e)); }
  }
  throw new Error(errs.join(' | '));
}

function geminiVoice_(b64, mime, prompt, modelList) {
  const props = PropertiesService.getScriptProperties(), key = props.getProperty('GEMINI_KEY');
  if (!key) throw new Error('Chưa có key Gemini.');
  const textOnly = mime === 'text/none';
  if (!textOnly && (typeof b64 !== 'string' || !b64 || b64.length > 8000000)) throw new Error('Đoạn ghi âm hoặc ảnh trống hay quá dài');
  if (!textOnly && !/^(audio|image)\/[a-z0-9.+-]+$/.test(String(mime || ''))) mime = 'audio/wav';
  const body = { contents: [{ role: 'user', parts: textOnly ? [{ text: String(prompt || '').slice(0, 30000) }] : [{ text: String(prompt || '').slice(0, 30000) }, { inline_data: { mime_type: mime, data: b64 } }] }],
    generationConfig: { temperature: 0, maxOutputTokens: 2048, responseMimeType: 'application/json' } };
  let models = String(modelList || props.getProperty('GEMINI_MODEL') || 'gemini-3.6-flash,gemini-flash-latest,gemini-3.5-flash-lite,gemini-2.5-flash-lite').split(',').map(x => x.trim()).filter(Boolean);
  const cache = CacheService.getScriptCache(), ok = modelList ? '' : cache.get('gemini_ok');
  if (ok && models.indexOf(ok) > 0) models = [ok].concat(models.filter(m => m !== ok));
  let last = '';
  for (let i = 0; i < models.length; i++) {
    const m = models[i], gc = Object.assign({}, body.generationConfig);
    if (/^gemini-3/.test(m)) gc.thinkingConfig = { thinkingLevel: 'minimal' };
    else if (/^gemini-2\.5-flash$/.test(m)) gc.thinkingConfig = { thinkingBudget: 0 };
    const r = UrlFetchApp.fetch('https://generativelanguage.googleapis.com/v1beta/models/' + encodeURIComponent(m) + ':generateContent', {
      method: 'post', contentType: 'application/json', headers: { 'x-goog-api-key': key }, payload: JSON.stringify(Object.assign({}, body, { generationConfig: gc })), muteHttpExceptions: true });
    const code = r.getResponseCode(), txt = r.getContentText();
    if (code === 200) {
      const j = JSON.parse(txt), c = (j.candidates || [])[0], parts = (c && c.content && c.content.parts) || [];
      if (!modelList && (i > 0 || !ok)) cache.put('gemini_ok', m, 21600);
      return parts.filter(p => !p.thought).map(p => p.text || '').join('');
    }
    last = code;
    /* Sai key thì dừng; quá tải (503), hết lượt (429), lỗi máy chủ hay model không có thì thử model kế tiếp */
    if (code === 401 || code === 403) break;
    if (code === 429 || code >= 500) Utilities.sleep(400);
  }
  if (last === 401 || last === 403) throw new Error('Key Gemini không đúng hoặc đã bị khóa (lỗi ' + last + ').');
  if (last === 429) throw new Error('Gemini đã hết lượt miễn phí tạm thời. Thử lại sau ít phút.');
  if (last >= 500) throw new Error('Gemini đang quá tải. Thử lại sau ít phút.');
  throw new Error('Gemini báo lỗi ' + last + '.');
}

/** Lối tắt iPhone (Nhấn 2 lần mặt lưng): AI đọc ảnh chụp màn hình app ngân hàng, trả về phần đuôi link để app mở cửa sổ xác nhận.
 * Luôn trả chuỗi dạng 'them=1&a=SỐ_TIỀN&n=NỘI_DUNG&c=DANH_MỤC'. AI lỗi thì trả 'them=1&e=LÝ_DO' (app vẫn mở cửa sổ trống để tự gõ). */
function aiShot_(b64, mime, t, text) {
  const q = aiShotQ_(b64, mime, text);
  t = String(t || '');
  if (/^[A-Za-z0-9_-]{4,40}$/.test(t)) CacheService.getScriptCache().put('shot_' + t, q, 600);
  return q;
}

/** App hỏi kết quả đọc ảnh theo mã t (Lối tắt mở app trước, gửi ảnh sau). Chưa xong thì trả chuỗi rỗng. */
function shotGet_(t) {
  t = String(t || '');
  if (!/^[A-Za-z0-9_-]{4,40}$/.test(t)) return '';
  return CacheService.getScriptCache().get('shot_' + t) || '';
}

function aiShotQ_(b64, mime, text) {
  try {
    const ocr = String(text || '').trim().slice(0, 6000);
    const useText = !!ocr && !(typeof b64 === 'string' && b64);
    if (!useText && (typeof b64 !== 'string' || !b64)) throw new Error('Không nhận được ảnh chụp');
    if (!/^image\/[a-z0-9.+-]+$/.test(String(mime || ''))) mime = 'image/jpeg';
    const prompt = (useText ? 'Đây là chữ đọc được từ ảnh chụp màn hình app ngân hàng vừa thanh toán hoặc chuyển khoản (thứ tự có thể lộn xộn):\n<<<\n' + ocr + '\n>>>\nTìm SỐ TIỀN đã chi (VND) và nội dung giao dịch.\n' : 'Đây là ảnh chụp màn hình app ngân hàng vừa thanh toán hoặc chuyển khoản. Tìm SỐ TIỀN đã chi (VND) và nội dung giao dịch.\n')
      + 'Trả về duy nhất một JSON: {"amount": số nguyên VND không có dấu chấm, "note": "nội dung ngắn gọn tối đa 40 ký tự, để rỗng nếu không rõ", "cat": một trong an|xe|st|ms|khac}.\n'
      + 'Quy tắc cat: ăn uống, quán, cà phê, đồ ăn giao tận nơi => an; xăng, gửi xe, taxi, Grab/Be/Xanh SM đi xe => xe; siêu thị, tạp hóa, cửa hàng tiện lợi => st; mua sắm, shop => ms; không rõ => khac.\n'
      + 'Không đưa số tài khoản, số thẻ hay họ tên đầy đủ người nhận vào note. Nếu không thấy số tiền thì amount = 0.';
    const models = PropertiesService.getScriptProperties().getProperty('GEMINI_SHOT_MODEL') || 'gemini-3.5-flash-lite,gemini-2.5-flash-lite,gemini-flash-latest,gemini-3.6-flash';
    const t = String(geminiVoice_(useText ? '' : b64, useText ? 'text/none' : mime, prompt, models) || '').replace(/^\s*```(?:json)?/i, '').replace(/```\s*$/, '').trim();
    let j; try { j = JSON.parse(t); } catch (x) { throw new Error('AI trả kết quả khó đọc, anh chụp lại hoặc gõ tay nhé'); }
    const a = Math.round(Number(j.amount) || 0);
    const note = String(j.note || '').replace(/[0-9]{8,}/g, '').trim().slice(0, 40);
    const cat = ['an', 'xe', 'st', 'ms', 'khac'].indexOf(j.cat) >= 0 ? j.cat : 'an';
    if (!(a > 0)) return 'them=1&e=' + encodeURIComponent('Chưa đọc được số tiền, anh gõ tay nhé');
    return 'them=1&a=' + a + (note ? '&n=' + encodeURIComponent(note) : '') + '&c=' + cat;
  } catch (e) {
    return 'them=1&e=' + encodeURIComponent(String((e && e.message) || e).slice(0, 120));
  }
}

/** Nhắc việc, việc thuộc Thẻ tín dụng: AI đọc ảnh sao kê, trả {amount, due, stmt, card}.
 * amount = dư nợ cuối kỳ (tổng phải thanh toán, KHÔNG phải mức tối thiểu); due = hạn thanh toán; stmt = ngày sao kê (YYYY-MM-DD). */
/** Đọc điều khoản hoàn tiền từ link (PDF hoặc trang web) bằng Gemini, trả về mã MCC loại trừ, MCC từng mục hoàn, ghi chú thể lệ viết lại.
 *  ctx = JSON chuỗi {exc, rules:[{id,n,m}], note} là thiết lập hiện tại của thẻ để AI đối chiếu. Chỉ nhận link https. */
function aiTerms_(url, ctx) {
  url = String(url || '').trim();
  if (!/^https:\/\/[^\s]{4,500}$/.test(url)) throw new Error('Link phải bắt đầu bằng https://');
  let cur = {}; try { cur = JSON.parse(String(ctx || '{}')) || {}; } catch (x) { cur = {}; }
  const r = UrlFetchApp.fetch(url, { muteHttpExceptions: true, followRedirects: true, headers: { 'User-Agent': 'Mozilla/5.0 (compatible; SoVi/1.0)' } });
  const code = r.getResponseCode();
  if (code !== 200) throw new Error('Không mở được link (lỗi ' + code + ')');
  const bytes = r.getContent();
  if (bytes.length > 12000000) throw new Error('Tệp quá lớn (trên 12MB)');
  const ct = String((r.getHeaders() || {})['Content-Type'] || '').toLowerCase();
  const isPdf = /pdf/.test(ct) || /\.pdf(\?|#|$)/i.test(url) || (bytes.length > 4 && bytes[0] === 37 && bytes[1] === 80 && bytes[2] === 68 && bytes[3] === 70);
  const rules = (cur.rules || []).slice(0, 20).map(x => String(x.id || '').slice(0, 12) + ' | ' + String(x.n || '').slice(0, 40) + ' | ' + String(x.m || '').slice(0, 400)).join('\n');
  const prompt = 'Đây là điều khoản hoàn tiền thẻ ngân hàng tiếng Việt. So với thiết lập hiện tại của thẻ, trích xuất bản mới nhất theo tài liệu. Trả về duy nhất một JSON: '
    + '{"effective":"YYYY-MM-DD hoặc rỗng","exc":"mã MCC loại trừ, không hoàn tiền, ngăn cách bằng dấu phẩy, dải dạng 5815-5818","rules":{"id mục hoàn tiền":"mã MCC thuộc mục đó, dải dạng 3000-3308"},"note":"ghi chú thể lệ viết lại","rates":"chỉ ghi nếu tài liệu đổi mức % hoặc mức hoàn tối đa so với thiết lập, ngắn gọn, rỗng nếu không đổi"}. '
    + 'Quy tắc: chỉ dùng mã MCC 4 số có ghi rõ trong tài liệu, không suy đoán. Mục nào tài liệu không liệt kê mã MCC thì để chuỗi rỗng ở mục đó. Tài liệu không có danh sách loại trừ thì exc để rỗng. '
    + 'note viết tiếng Việt dễ hiểu, tối đa 700 ký tự: cách tính hoàn tiền, điều kiện, hạn mức, và nếu có thì danh sách siêu thị, thương hiệu được hoàn. Không đưa số thẻ hay số tài khoản.\n'
    + 'Thiết lập hiện tại.\nMCC loại trừ: ' + String(cur.exc || '').slice(0, 1500) + '\nCác mục hoàn tiền (id | tên | MCC):\n' + rules + '\nGhi chú hiện tại: ' + String(cur.note || '').slice(0, 800);
  const parts = [{ text: prompt }];
  if (isPdf) parts.push({ inline_data: { mime_type: 'application/pdf', data: Utilities.base64Encode(bytes) } });
  else {
    let html = r.getContentText();
    html = html.replace(/<(script|style|noscript)[\s\S]*?<\/\1>/gi, ' ').replace(/<[^>]+>/g, ' ').replace(/&nbsp;/g, ' ').replace(/&amp;/g, '&').replace(/\s+/g, ' ').trim();
    if (html.length < 200) throw new Error('Trang này không có chữ đọc được, thử link PDF');
    parts.push({ text: 'Nội dung trang:\n' + html.slice(0, 60000) });
  }
  const props = PropertiesService.getScriptProperties(), key = props.getProperty('GEMINI_KEY');
  if (!key) throw new Error('Chưa có key Gemini.');
  const models = String(props.getProperty('GEMINI_TERMS_MODEL') || 'gemini-3.6-flash,gemini-flash-latest,gemini-2.5-flash,gemini-3.5-flash-lite').split(',').map(x => x.trim()).filter(Boolean);
  let text = '', last = 0;
  for (let i = 0; i < models.length; i++) {
    const m = models[i], gc = { temperature: 0, maxOutputTokens: 8192, responseMimeType: 'application/json' };
    if (/^gemini-3/.test(m)) gc.thinkingConfig = { thinkingLevel: 'low' };
    const g = UrlFetchApp.fetch('https://generativelanguage.googleapis.com/v1beta/models/' + encodeURIComponent(m) + ':generateContent', {
      method: 'post', contentType: 'application/json', headers: { 'x-goog-api-key': key }, muteHttpExceptions: true,
      payload: JSON.stringify({ contents: [{ role: 'user', parts: parts }], generationConfig: gc }) });
    last = g.getResponseCode();
    if (last === 200) {
      const j = JSON.parse(g.getContentText()), c = (j.candidates || [])[0], ps = (c && c.content && c.content.parts) || [];
      text = ps.filter(p => !p.thought).map(p => p.text || '').join('');
      break;
    }
    if (last === 401 || last === 403 || last === 400) break;
  }
  if (!text) throw new Error(last === 429 || last === 503 ? 'Gemini đang quá tải. Thử lại sau ít phút.' : 'AI chưa đọc được tài liệu (lỗi ' + last + ')');
  let j; try { j = JSON.parse(String(text).replace(/^\s*```(?:json)?/i, '').replace(/```\s*$/, '').trim()); } catch (x) { throw new Error('AI trả kết quả khó đọc, thử lại'); }
  const mcc = v => String(v || '').split(/[,;\s]+/).filter(t => /^\d{4}(-\d{4})?$/.test(t)).slice(0, 400).join(',');
  const out = { effective: /^\d{4}-\d{2}-\d{2}$/.test(String(j.effective || '')) ? String(j.effective) : '', exc: mcc(j.exc), rules: {}, note: String(j.note || '').replace(/[0-9]{9,}/g, '').slice(0, 900), rates: String(j.rates || '').slice(0, 300) };
  Object.keys(j.rules || {}).slice(0, 20).forEach(id => { if (/^[A-Za-z0-9_]{1,12}$/.test(id)) out.rules[id] = mcc(j.rules[id]); });
  return out;
}

function aiStmt_(b64, mime) {
  if (typeof b64 !== 'string' || !b64) throw new Error('Không nhận được ảnh');
  if (!/^image\/[a-z0-9.+-]+$/.test(String(mime || ''))) mime = 'image/jpeg';
  const prompt = 'Đây là ảnh chụp sao kê hoặc thông tin thanh toán thẻ tín dụng tiếng Việt. Trả về duy nhất một JSON: {"amount": số nguyên VND, "due": "YYYY-MM-DD", "stmt": "YYYY-MM-DD", "card": "tên thẻ nếu thấy"}.\n'
    + 'amount = dư nợ cuối kỳ, tức tổng số tiền phải thanh toán. KHÔNG lấy số thanh toán tối thiểu, không lấy dư nợ kỳ trước. due = hạn thanh toán. stmt = ngày sao kê. Ngày dạng dd/mm/yyyy thì đổi sang YYYY-MM-DD. Đọc đúng dấu chấm phân cách hàng nghìn kiểu Việt Nam.\n'
    + 'Không thấy thông tin nào thì để amount 0 hoặc để chuỗi rỗng. Không bịa số. Không đưa số thẻ hay số tài khoản vào card.';
  const models = PropertiesService.getScriptProperties().getProperty('GEMINI_SHOT_MODEL') || 'gemini-3.5-flash-lite,gemini-2.5-flash-lite,gemini-flash-latest,gemini-3.6-flash';
  const t = String(geminiVoice_(b64, mime, prompt, models) || '').replace(/^\s*```(?:json)?/i, '').replace(/```\s*$/, '').trim();
  let j; try { j = JSON.parse(t); } catch (x) { throw new Error('AI trả kết quả khó đọc, thử chụp rõ hơn'); }
  const d = v => /^\d{4}-\d{2}-\d{2}$/.test(String(v || '')) ? String(v) : '';
  return { amount: Math.max(0, Math.round(Number(j.amount) || 0)), due: d(j.due), stmt: d(j.stmt), card: String(j.card || '').replace(/[0-9]{6,}/g, '').slice(0, 40) };
}

/** Gemini đọc ảnh voucher / thẻ cào / mã nạp: trả về tiêu đề, hạn dùng, mã và ghi chú ngắn. */
function aiVoucher_(b64, mime) {
  if (typeof b64 !== 'string' || !b64) throw new Error('Không nhận được ảnh');
  if (!/^image\/[a-z0-9.+-]+$/.test(String(mime || ''))) mime = 'image/jpeg';
  const prompt = 'Đây là ảnh chụp voucher, mã giảm giá, thẻ cào hoặc thẻ nạp điện thoại/data tiếng Việt. Trả về duy nhất một JSON: {"title": "tên thương hiệu + ưu đãi viết NGẮN, KHÔNG ghi chữ Voucher, KHÔNG ghi câu dài. Đổi số tiền: 40.000 VNĐ thành 40K, 159.000 VNĐ thành 159K. Ví dụ: Giảm 40.000 VNĐ cho hóa đơn từ 159.000 VNĐ viết thành Highland Coffee giảm 40K/159K; Giảm 30K cho đơn từ 120K viết thành Highland Coffee giảm 30K/120K; không có điều kiện tối thiểu thì chỉ ghi giảm 40K", "exp": "YYYY-MM-DD", "code": "mã voucher hoặc mã nạp nếu thấy rõ", "note": "ghi chú ngắn gọn: điều kiện áp dụng, nơi dùng, cú pháp nạp nếu có, tối đa 300 ký tự"}.\n'
    + 'exp = hạn sử dụng. Ngày dạng dd/mm/yyyy thì đổi sang YYYY-MM-DD. Không thấy thông tin nào thì để chuỗi rỗng. Không bịa. Không đưa số thẻ ngân hàng hay số tài khoản vào kết quả.';
  const models = PropertiesService.getScriptProperties().getProperty('GEMINI_SHOT_MODEL') || 'gemini-3.5-flash-lite,gemini-2.5-flash-lite,gemini-flash-latest,gemini-3.6-flash';
  const t = String(geminiVoice_(b64, mime, prompt, models) || '').replace(/^\s*```(?:json)?/i, '').replace(/```\s*$/, '').trim();
  let j; try { j = JSON.parse(t); } catch (x) { throw new Error('AI trả kết quả khó đọc, thử chụp rõ hơn'); }
  const d = v => /^\d{4}-\d{2}-\d{2}$/.test(String(v || '')) ? String(v) : '';
  return { title: String(j.title || '').slice(0, 80), exp: d(j.exp), code: String(j.code || '').slice(0, 80), note: String(j.note || '').slice(0, 600) };
}

/** Groq: Whisper chuyển ghi âm thành chữ, rồi model chat tách khoản chi. Key ở Thuộc tính tập lệnh GROQ_KEY. */
function groqVoice_(b64, mime, prompt) {
  const props = PropertiesService.getScriptProperties(), key = props.getProperty('GROQ_KEY');
  if (!key) throw new Error('Chưa có key Groq.');
  const base = 'https://api.groq.com/openai/v1/', auth = { Authorization: 'Bearer ' + key };
  const why = c => c === 401 || c === 403 ? 'Key Groq không đúng hoặc đã bị khóa (lỗi ' + c + ').' : c === 429 ? 'Groq đã hết lượt miễn phí tạm thời. Thử lại sau ít phút.' : c >= 500 ? 'Groq đang quá tải. Thử lại sau ít phút.' : 'Groq báo lỗi ' + c + '.';
  if (!/^audio\/[a-z0-9.+-]+$/.test(String(mime || ''))) mime = 'audio/wav';
  const ext = /webm/.test(mime) ? 'webm' : /mp4|m4a|aac/.test(mime) ? 'm4a' : /ogg/.test(mime) ? 'ogg' : 'wav';
  let heard = '', code = 0;
  const wm = String(props.getProperty('GROQ_STT_MODEL') || 'whisper-large-v3,whisper-large-v3-turbo').split(',').map(x => x.trim()).filter(Boolean);
  for (let i = 0; i < wm.length; i++) {
    const r = UrlFetchApp.fetch(base + 'audio/transcriptions', { method: 'post', headers: auth, muteHttpExceptions: true,
      payload: { file: Utilities.newBlob(Utilities.base64Decode(b64), mime, 'ghi-am.' + ext), model: wm[i], language: 'vi', response_format: 'json', temperature: '0', prompt: String(props.getProperty('GROQ_VOCAB') || 'Phở bò 40K tiền mặt. Gà KFC 127K mDigi. Grab 85K StepUp. Cà phê 50K Spark. Vé máy bay 2tr4 Amex. Lazada 300K Visa Online. VIB Max, Boundless, Prime, UOB, Shopee, ShopeeFood, Lotte, Circle K.') } });
    code = r.getResponseCode();
    if (code === 200) { heard = String((JSON.parse(r.getContentText()) || {}).text || '').trim(); break; }
    if (code === 401 || code === 403) break;
  }
  if (code !== 200) throw new Error(why(code));
  if (!heard) return JSON.stringify({ heard: '', items: [] });
  const ask = String(prompt || '').slice(0, 30000) + '\nLƯU Ý: không có file ghi âm, câu Kevin nói đã được chuyển thành chữ (có thể sai chính tả): «' + heard + '». Đặt "heard" đúng bằng câu này rồi tách khoản. Tên thẻ hay bị nghe sai: MDZ, em đi gi, em đi zi = mDigi; tép ắp, xì tép = StepUp; xi pác, x pác = Spark; e mếch = Amex; pram, praim = Prime. Chọn thẻ gần âm nhất và bỏ tên thẻ khỏi note. Chỉ trả về JSON.';
  const cm = String(props.getProperty('GROQ_MODEL') || 'openai/gpt-oss-120b,openai/gpt-oss-20b').split(',').map(x => x.trim()).filter(Boolean);
  for (let i = 0; i < cm.length; i++) {
    const r = UrlFetchApp.fetch(base + 'chat/completions', { method: 'post', contentType: 'application/json', headers: auth, muteHttpExceptions: true,
      payload: JSON.stringify({ model: cm[i], temperature: 0, response_format: { type: 'json_object' }, messages: [{ role: 'user', content: ask }] }) });
    code = r.getResponseCode();
    if (code === 200) {
      const j = JSON.parse(r.getContentText()), txt = String((((j.choices || [])[0] || {}).message || {}).content || '');
      try { const o = JSON.parse(txt); o.heard = heard; return JSON.stringify(o); } catch (e) { return txt; }
    }
    if (code === 401 || code === 403) break;
    if (code === 429 || code >= 500) Utilities.sleep(400);
  }
  throw new Error(why(code));
}

/** File Sheet lưu dữ liệu: file đang gắn với project, nếu project không gắn file nào thì tự tạo file "Sổ ví - dữ liệu" và nhớ lại. */
function ss_() {
  const cur = SpreadsheetApp.getActive();
  if (cur) return cur;
  const p = PropertiesService.getScriptProperties(), id = p.getProperty('SHEET_ID');
  if (id) return SpreadsheetApp.openById(id);
  const ss = SpreadsheetApp.create('Sổ ví - dữ liệu');
  p.setProperty('SHEET_ID', ss.getId());
  return ss;
}

/** Chạy trong trình soạn Apps Script để xem link file Sheet đang lưu dữ liệu. */
function xemFileDuLieu() {
  const url = ss_().getUrl();
  Logger.log('File dữ liệu: ' + url);
  return url;
}

function dataSheet_() {
  const ss = ss_();
  let s = ss.getSheetByName(DATA_SHEET);
  if (!s) {
    s = ss.insertSheet(DATA_SHEET);
    s.getRange(1, 1, 1, 3).setValues([['key', 'json', 'updatedAt']]);
    s.setFrozenRows(1);
  }
  return s;
}

/** Đọc toàn bộ số liệu. Trả về {key: {json, t}}. */
function loadAll_() {
  const s = dataSheet_();
  seedIfEmpty_(s);
  const v = s.getDataRange().getValues(), docs = {};
  for (let i = 1; i < v.length; i++) {
    const k = String(v[i][0] || '');
    if (KEY_RE.test(k)) docs[k] = { json: String(v[i][1] || ''), t: Number(v[i][2]) || 0 };
  }
  return docs;
}

/** Lưu 1 tháng (hoặc cài đặt). summary: dòng tóm tắt cho trang Tổng hợp. Trả về thời điểm lưu. */
function saveDoc_(key, json, summary) {
  if (!KEY_RE.test(key)) throw new Error('Mã dữ liệu không hợp lệ');
  if (typeof json !== 'string' || json.length > 45000) throw new Error('Dữ liệu quá lớn');
  JSON.parse(json);
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  let t;
  try {
    const s = dataSheet_(), row = findRow_(s, key);
    t = Date.now();
    if (row) s.getRange(row, 2, 1, 2).setValues([[json, t]]);
    else s.appendRow([key, json, t]);
    if (summary && /^m\d{4}-\d{2}$/.test(key)) upsertSummary_(key.slice(1), summary);
  } finally { lock.releaseLock(); }
  if (key === 'todo-due' || key === 'todo-promo') { try { dongBoNhacViec_(); } catch (e) { console.warn('Lịch Nhắc việc: ' + e); } }
  return t;
}

/** Cập nhật trang Tổng hợp cho nhiều tháng một lúc (gọi khi mở app). */
function saveSummaries_(map) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    Object.keys(map || {}).forEach(k => { if (/^\d{4}-\d{2}$/.test(k)) upsertSummary_(k, map[k]); });
    return true;
  } finally { lock.releaseLock(); }
}

function deleteDoc_(key) {
  if (!KEY_RE.test(key)) throw new Error('Mã dữ liệu không hợp lệ');
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const s = dataSheet_(), row = findRow_(s, key);
    if (row) s.deleteRow(row);
    const sm = ss_().getSheetByName(SUMMARY_SHEET);
    if (sm && /^m\d{4}-\d{2}$/.test(key)) { const r = findRow_(sm, key.slice(1)); if (r) sm.deleteRow(r); }
    return true;
  } finally { lock.releaseLock(); }
}

function findRow_(s, key) {
  const v = s.getDataRange().getValues();
  for (let i = 1; i < v.length; i++) if (String(v[i][0]) === key) return i + 1;
  return 0;
}

function upsertSummary_(monthKey, summary) {
  const ss = ss_();
  let s = ss.getSheetByName(SUMMARY_SHEET);
  if (!s) {
    s = ss.insertSheet(SUMMARY_SHEET, 0);
    s.getRange(1, 1, 1, SUMMARY_HEAD.length).setValues([SUMMARY_HEAD]).setFontWeight('bold');
    s.setFrozenRows(1);
    s.getRange('A:A').setNumberFormat('@');
    s.getRange('C:K').setNumberFormat('#,##0');
  }
  const row = [monthKey].concat(summary.slice(0, SUMMARY_HEAD.length - 1));
  const r = findRow_(s, monthKey);
  if (r) s.getRange(r, 1, 1, row.length).setValues([row]);
  else s.appendRow(row);
  const n = s.getLastRow();
  if (n > 2) s.getRange(2, 1, n - 1, SUMMARY_HEAD.length).sort({ column: 1, ascending: false });
}

/** Lần chạy đầu: nạp sẵn số liệu tháng 12/2026 và 1/2027 chuyển từ bản Claude. */
function seedIfEmpty_(s) {
  if (s.getLastRow() > 1) return;
  const seed = SEED_;
  const t = Date.now();
  Object.keys(seed).forEach(k => s.appendRow([k, JSON.stringify(seed[k]), t]));
}

const SEED_ = {};

/**
 * Nhắc kiểm tra sao kê qua Lịch Google (thay cho nhắc trong tab Nhắc việc).
 * Chạy hàm caiNhacSaoKe MỘT LẦN và bấm cho phép truy cập Lịch. Sau đó mỗi đêm (0–1h) app tự kiểm tra từng thẻ
 * theo Thiết lập thẻ: "Thông báo sao kê" (Không báo / Ngày sao kê / Sau 1–3 ngày, mặc định Sau 2 ngày),
 * "Giờ báo" (mặc định 09:00), "Tắt thông báo khi không có giao dịch" (mặc định bật).
 * Đến ngày báo thì tạo sự kiện trong Lịch Google đúng giờ báo, có nhắc trên điện thoại.
 */
function caiNhacSaoKe() {
  ScriptApp.getProjectTriggers().forEach(t => { if (t.getHandlerFunction() === 'nhacSaoKe') ScriptApp.deleteTrigger(t); });
  ScriptApp.newTrigger('nhacSaoKe').timeBased().everyDays(1).atHour(0).inTimezone('Asia/Ho_Chi_Minh').create();
  CalendarApp.getDefaultCalendar();
  Logger.log('Đã bật nhắc kiểm tra sao kê, tự chạy mỗi đêm 0–1h.');
  nhacSaoKe();
}

function tatNhacSaoKe() {
  ScriptApp.getProjectTriggers().forEach(t => { if (t.getHandlerFunction() === 'nhacSaoKe') ScriptApp.deleteTrigger(t); });
  Logger.log('Đã tắt nhắc kiểm tra sao kê.');
}

function nhacSaoKe(ngayThu) {
  const TZ = 'Asia/Ho_Chi_Minh', docs = loadAll_();
  const get = k => { try { return docs[k] ? JSON.parse(docs[k].json) : null; } catch (e) { return null; } };
  const cfg = get('sp-cfg') || {}, st = get('settings') || {}, cards = cfg.cards || {};
  const mk = Object.keys(docs).filter(k => /^m\d{4}-\d{2}$/.test(k)).sort().pop(), m = mk ? get(mk) : null;
  const names = {};
  ((m && m.cards) || []).forEach(c => { if (c && c.id && c.name) names[c.id] = c.name; });
  (cfg.wallets || []).forEach(w => { if (w && w.id && w.kind === 'credit' && !names[w.id]) names[w.id] = w.name; });
  const iso = d => d.toISOString().slice(0, 10), ddmm = x => x.split('-').reverse().join('/');
  const today = typeof ngayThu === 'string' && /^\d{4}-\d{2}-\d{2}$/.test(ngayThu) ? ngayThu : Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd');
  const txDocs = Object.keys(docs).filter(k => /^tx-/.test(k)).map(get).filter(Boolean);
  const props = PropertiesService.getScriptProperties();
  let made = 0;
  Object.keys(names).forEach(id => {
    const c = cards[id] || {};
    const days = c.remDays !== undefined && c.remDays !== null && c.remDays !== '' ? +c.remDays : (c.stmtRemind === false ? -1 : 2);
    if (!(days >= 0 && days <= 3)) return;
    const S = +((st.cardDays || {})[id]) || +c.stmtDay || 0;
    if (!S) return;
    const sd = new Date(today + 'T00:00:00Z'); sd.setUTCDate(sd.getUTCDate() - days);
    const y = sd.getUTCFullYear(), mo = sd.getUTCMonth(), last = n => new Date(Date.UTC(y, n + 1, 0)).getUTCDate();
    if (sd.getUTCDate() !== Math.min(S, last(mo))) return;
    const to = iso(sd), from = iso(new Date(Date.UTC(y, mo - 1, Math.min(S, last(mo - 1)) + 1)));
    let n = 0;
    txDocs.forEach(d => (d.list || []).forEach(x => { if (x && x.w === id && x.t !== 'i' && x.d >= from && x.d <= to) n++; }));
    if (!n && c.remSkip !== false) return;
    const key = 'nsk_' + id + '_' + to;
    if (props.getProperty(key)) return;
    const hm = /^\d{2}:\d{2}$/.test(c.remTime || '') ? c.remTime : '09:00';
    const start = new Date(today + 'T' + hm + ':00+07:00');
    const ev = CalendarApp.getDefaultCalendar().createEvent('🧾 Kiểm tra sao kê ' + names[id], start, new Date(start.getTime() + 15 * 60000),
      { description: 'Kỳ ' + ddmm(from) + ' – ' + ddmm(to) + ': ' + n + ' giao dịch.' });
    ev.removeAllReminders(); ev.addPopupReminder(0);
    props.setProperty(key, '1'); made++;
  });
  Logger.log('Nhắc sao kê ' + today + ': tạo ' + made + ' sự kiện.');
  return made;
}

/** Thử: tạo 1 sự kiện "Thử nhắc sao kê" sau 3 phút để xem Lịch nào nhận và điện thoại có báo không. Xóa sự kiện sau khi thử. */
function thuNhacLich() {
  const cal = CalendarApp.getDefaultCalendar(), start = new Date(Date.now() + 3 * 60000);
  const ev = cal.createEvent('🧾 Thử nhắc sao kê', start, new Date(start.getTime() + 15 * 60000));
  ev.removeAllReminders(); ev.addPopupReminder(0);
  Logger.log('Đã tạo sự kiện thử lúc ' + Utilities.formatDate(start, 'Asia/Ho_Chi_Minh', 'HH:mm') + ' trong lịch: ' + cal.getName());
}


/* ============ NHẮC VIỆC → LỊCH GOOGLE ============
 * Mỗi lần app lưu danh sách Nhắc việc, việc chưa xong có hạn từ hôm nay trở đi được ghi vào Lịch Google mặc định:
 * sự kiện 15 phút đúng giờ hạn, điện thoại báo lúc đến hạn và trước hạn theo "Nhắc tôi".
 * Nhắc trước hơn 4 tuần thì có thêm sự kiện "🔔" vào ngày nhắc (Lịch Google chỉ cho báo trước tối đa 4 tuần).
 * Sửa việc thì sửa sự kiện; xóa hoặc đánh dấu xong thì xóa sự kiện. Việc lặp: lần kế tiếp có sự kiện khi đánh dấu xong lần này.
 * Chạy tay dongBoNhacViec một lần để cấp quyền Lịch và ghi toàn bộ việc hiện có.
 */
const NV_ICON_ = { card: '💳', fee: '💸', bank: '🏦', renew: '🔄', id: '🪪', plane: '✈️', phone: '📱', gift: '🎁', shield: '🛡️', home: '🏠', alarm: '⏰' };

function dongBoNhacViec() { const r = dongBoNhacViec_(); Logger.log('Nhắc việc → Lịch: tạo/sửa ' + r.made + ', xóa ' + r.removed + ', giữ ' + r.kept + '.'); return r; }

function dongBoNhacViec_() {
  const lk = LockService.getScriptLock(); if (!lk.tryLock(20000)) return { made: 0, removed: 0, kept: 0 };
  try { return dongBoNhacViecCore_(); } finally { lk.releaseLock(); }
}

function dongBoNhacViecCore_() {
  const TZ = 'Asia/Ho_Chi_Minh', docs = loadAll_(), today = Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd');
  const tasks = [];
  ['todo-due', 'todo-promo'].forEach(k => {
    try { ((docs[k] ? JSON.parse(docs[k].json) : {}).tasks || []).forEach(t => { if (t && t.id) tasks.push(t); }); } catch (e) { }
  });
  const props = PropertiesService.getScriptProperties(), all = props.getProperties();
  const cal = CalendarApp.getDefaultCalendar(), want = {};
  let made = 0, removed = 0, kept = 0;
  const drop = ids => (ids || []).forEach(id => { try { const ev = cal.getEventById(id); if (ev) ev.deleteEvent(); } catch (e) { } });
  tasks.forEach(t => {
    if (t.done || !/^\d{4}-\d{2}-\d{2}$/.test(t.due || '') || t.due < today) return;
    const hm = /^\d{2}:\d{2}$/.test(t.time || '') ? t.time : '09:00';
    const rem = Math.max(0, Math.min(90, +t.remind || 0));
    const ic = NV_ICON_[t.icon] || (t.icon && t.icon.length <= 8 ? t.icon : '⏰');
    const title = ic + ' ' + t.title + (t.amount ? ' · ' + String(t.amount).replace(/\D/g, '').replace(/\B(?=(\d{3})+(?!\d))/g, '.') + 'đ' : '');
    const desc = [t.cardName ? 'Thẻ: ' + t.cardName : '', t.note || '', 'Tạo từ app Sổ ví (Nhắc việc).'].filter(Boolean).join('\n');
    const h = Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.MD5, JSON.stringify([title, desc, t.due, hm, rem]), Utilities.Charset.UTF_8));
    const k = 'nv_' + t.id; want[k] = 1;
    let old = null; try { old = all[k] ? JSON.parse(all[k]) : null; } catch (e) { }
    if (old && old.h === h) { kept++; return; }
    if (old) drop(old.ids);
    const start = new Date(t.due + 'T' + hm + ':00+07:00'), end = new Date(start.getTime() + 15 * 60000), ids = [];
    const ev = cal.createEvent(title, start, end, { description: desc });
    ev.removeAllReminders(); ev.addPopupReminder(0);
    if (rem > 0 && rem * 1440 <= 40320) ev.addPopupReminder(rem * 1440);
    ids.push(ev.getId());
    if (rem * 1440 > 40320) {
      const rs = new Date(start.getTime() - rem * 86400000);
      if (Utilities.formatDate(rs, TZ, 'yyyy-MM-dd') >= today) {
        const e2 = cal.createEvent('🔔 ' + title + ' (hạn ' + t.due.split('-').reverse().join('/') + ')', rs, new Date(rs.getTime() + 15 * 60000), { description: desc });
        e2.removeAllReminders(); e2.addPopupReminder(0); ids.push(e2.getId());
      }
    }
    props.setProperty(k, JSON.stringify({ h: h, ids: ids })); made++;
  });
  Object.keys(all).forEach(k => { if (/^nv_/.test(k) && !want[k]) { try { drop(JSON.parse(all[k]).ids); } catch (e) { } props.deleteProperty(k); removed++; } });
  return { made: made, removed: removed, kept: kept };
}
return fnMap_();
