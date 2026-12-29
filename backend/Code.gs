// Extensions > Apps Script داخل شيت فاضي، ثم Deploy > Web app (Execute as: Me, Access: Anyone)
// اختياري: ضع إيميلك هنا ليصلك تنبيه فوري عند كل رد جديد (اتركه فارغًا لإيقاف التنبيه)
const OWNER_EMAIL = '';
const SEND_USER_EMAIL = true; // يرسل ملخص + برومبت تلقائيًا لو المستخدم ساب إيميل صحيح
const COLS = ['time', 'time_note', 'work', 'tried', 'tried_note', 'gain', 'contact'];

function doPost(e) {
  const out = o => ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
  if (!e || !e.postData || e.postData.length > 5000) return out({ ok: false });

  const d = JSON.parse(e.postData.contents || '{}');
  if (d.website) return out({ ok: true }); // Honeypot

  const safe = v => {
    v = String(v || '').slice(0, 800);
    return /^[=+\-@\t\r]/.test(v) ? "'" + v : v;
  };

  const s = SpreadsheetApp.getActiveSpreadsheet().getSheets()[0];
  if (!s.getLastRow()) s.appendRow(['date'].concat(COLS));
  s.appendRow([new Date()].concat(COLS.map(k => safe(d[k]))));

  const contact = String(d.contact || '').trim();
  const isEmail = /^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(contact);

  // تنبيه اختياري لصاحب الاستبيان
  if (OWNER_EMAIL) {
    try {
      MailApp.sendEmail({
        to: OWNER_EMAIL,
        subject: 'رد جديد في استبيان «خريطة وقتك»',
        body:
          'اللي أكل الوقت: ' + (d.time || '-') + '\n' +
          'ملاحظات الوقت: ' + (d.time_note || '-') + '\n' +
          'شكل اليوم: ' + (d.work || '-') + '\n' +
          'التجربة مع AI: ' + (d.tried || '-') + '\n' +
          'ملاحظات AI: ' + (d.tried_note || '-') + '\n' +
          'الوقت هيروح لـ: ' + (d.gain || '-') + '\n' +
          'التواصل: ' + (contact || '-')
      });
    } catch (_) {}
  }

  // رد تلقائي اختياري للمستخدم لو ساب إيميل صحيح
  if (SEND_USER_EMAIL && isEmail) {
    try {
      const tn = String(d.time_note || '').trim();
      const trn = String(d.tried_note || '').trim();
      const prompt =
        'أنت مساعد عملي متخصص في تبسيط الشغل وتوفير الوقت.\n' +
        'وضعي الحالي: ' + (d.work || 'شغلي اليومي') + '.\n' +
        'أكتر حاجة أكلت وقتي الأسبوع ده: ' + (d.time || 'تنظيم وقتي') + (tn ? ' (' + tn + ')' : '') + '.\n' +
        'خبرتي الحالية مع AI في الحاجة دي: ' + (d.tried || 'لسه بجرب') + (trn ? ' (' + trn + ')' : '') + '.\n' +
        'لو رجّعت وقت، عايز يروح لـ: ' + (d.gain || 'توفير الوقت') + '.\n\n' +
        'المطلوب منك (بالعامية المصرية البسيطة وبشكل مباشر بدون كلام نظري):\n' +
        '1. ادّيني أسرع خطة عملية من 3 خطوات أطبّقها الأسبوع ده.\n' +
        '2. اعملّي قالب أو مسودة جاهزة أقدر أستخدمها فورًا النهاردة.\n' +
        '3. اسألني سؤال واحد بس لو محتاج تفهم تفصيلة تخلّي النتيجة أدق.';

      MailApp.sendEmail({
        to: contact,
        subject: 'خريطة وقتك + برومبت AI جاهز على مقاسك',
        body:
          'أهلًا، شكرًا على وقتك في استبيان «خريطة وقتك».\n\n' +
          'ملخصك:\n' +
          '- اللي أكل الوقت: ' + (d.time || '-') + '\n' +
          '- التجربة مع AI: ' + (d.tried || '-') + '\n' +
          '- الوقت هيروح لـ: ' + (d.gain || '-') + '\n\n' +
          'انسخ البرومبت ده والصقه في ChatGPT أو Gemini وابدأ:\n\n' +
          prompt + '\n\n' +
          'Artelligence'
      });
    } catch (_) {}
  }

  return out({ ok: true });
}
