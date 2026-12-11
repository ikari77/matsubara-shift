// Claude（Anthropic API）に空いているマスの下書きを考えてもらう
// スクリプトプロパティ ANTHROPIC_API_KEY が必要（任意で AI_MODEL）

function apiAiDraft(pin, payload) {
  return wrap_(() => {
    assertAdmin_(pin);
    const apiKey = PROPS.getProperty('ANTHROPIC_API_KEY');
    if (!apiKey) throw new Error('AIを使うには、スクリプトプロパティ ANTHROPIC_API_KEY の登録が必要です');

    const work = payload.types.filter(t => t.category === '出勤');
    if (!work.length) throw new Error('「出勤」のシフト種類がありません');
    const codes = 'ABCDEFGHIJKLMNOPQRSTUVWXYZ';
    const codeOf = {}, labelOf = {};
    work.forEach((t, i) => { codeOf[t.label] = codes[i]; labelOf[codes[i]] = t.label; });

    // 次回のために指示を残す（失敗しても続ける）
    try { saveRule_('aiLastInstruction', payload.instruction || ''); } catch (e) { console.warn(e); }
    const prompt = buildAiPrompt_(payload, work, codeOf);
    const t0 = Date.now();
    const res = UrlFetchApp.fetch('https://api.anthropic.com/v1/messages', {
      method: 'post',
      contentType: 'application/json',
      headers: { 'x-api-key': apiKey, 'anthropic-version': '2023-06-01' },
      payload: JSON.stringify({
        model: PROPS.getProperty('AI_MODEL') || 'claude-sonnet-5-5',
        max_tokens: 16000,
        system: 'あなたは就労継続支援B型事業所のシフト作成担当です。条件を守って、空いているマスに入れるシフトを考えます。回答は指定されたJSONの形で返します。',
        messages: [{ role: 'user', content: prompt }],
        output_config: {
          effort: PROPS.getProperty('AI_EFFORT') || 'low',
          format: {
            type: 'json_schema',
            schema: {
              type: 'object',
              properties: {
                rows: {
                  type: 'array',
                  items: {
                    type: 'object',
                    properties: {
                      no: { type: 'integer' },
                      line: { type: 'string', description: '1日目から順に1日1文字。シフトの記号か、入れない日は「・」' },
                    },
                    required: ['no', 'line'],
                    additionalProperties: false,
                  },
                },
                comment: { type: 'string' },
              },
              required: ['rows', 'comment'],
              additionalProperties: false,
            },
          },
        },
      }),
      muteHttpExceptions: true,
    });
    const code = res.getResponseCode();
    const body = res.getContentText();
    if (code >= 300) {
      console.error(body);
      let msg = body;
      try { msg = JSON.parse(body).error.message; } catch (e) {}
      throw new Error('AIの呼び出しに失敗しました（' + code + '）：' + msg);
    }
    const data = JSON.parse(body);
    console.log('AI応答 ' + ((Date.now() - t0) / 1000) + '秒, stop=' + data.stop_reason + ', usage=' + JSON.stringify(data.usage));
    if (data.stop_reason === 'max_tokens') throw new Error('AIの回答が長すぎて途中で切れました。もう一度試してください');
    if (data.stop_reason === 'refusal') throw new Error('AIが回答を断りました。指示の書き方を変えて試してください');
    const text = (data.content || []).filter(c => c.type === 'text').map(c => c.text).join('');
    let json;
    try { json = parseJsonLoose_(text); }
    catch (e) { console.warn('読めない回答: ' + text.slice(0, 1000)); throw new Error('AIの回答を読み取れませんでした（AIの返事：' + text.slice(0, 120) + '）'); }
    // line（1日1文字）を days 形式にそろえる
    (json.rows || []).forEach(r => {
      r.days = {};
      Array.from(String(r.line || '').replace(/\s/g, '')).forEach((ch, i) => {
        if (ch !== '・' && ch !== '.' && ch !== '休' && ch !== '有') r.days[String(i + 1)] = ch;
      });
    });

    // 検証：空いているマスだけ、出勤の種類だけ、その月の日付だけ
    const days = payload.days.map(d => d.date);
    const out = [];
    const skipped = [];
    (json.rows || []).forEach(r => {
      const st = payload.staff.find(s => Number(s.no) === Number(r.no));
      if (!st) return;
      Object.keys(r.days || {}).forEach(d => {
        const idx = Number(d) - 1;
        const label = labelOf[String(r.days[d]).trim().toUpperCase()];
        if (!label || idx < 0 || idx >= days.length) { skipped.push(st.name + ' ' + d + '日'); return; }
        if (st.current[idx]) { skipped.push(st.name + ' ' + d + '日（入力済み）'); return; }
        out.push({ staffId: st.id, date: days[idx], value: label });
      });
    });
    return { assignments: out, comment: String(json.comment || ''), skipped };
  });
}

function buildAiPrompt_(p, work, codeOf) {
  const dowJ = ['日', '月', '火', '水', '木', '金', '土'];
  const dayLine = p.days.map((d, i) => (i + 1) + '(' + dowJ[d.dow] + (d.holiday ? '祝' : '') + ')').join(' ');
  const cellMark = v => {
    if (!v) return '・';
    if (codeOf[v]) return codeOf[v];
    const t = p.types.find(x => x.label === v);
    if (t && t.category === '有給') return '有';
    return '休';
  };
  const staffLines = p.staff.map(s => {
    const info = [
      '週の出勤日数:' + (s.weeklyDays || '指定なし'),
      '今月の目安:' + (s.target ? (s.target.lo === s.target.hi ? s.target.lo : s.target.lo + '〜' + s.target.hi) + '日' : '指定なし'),
      '勤務時間:' + (s.hours || '-'),
      '既定シフト:' + (codeOf[s.defaultShift] || '指定なし'),
      '決まった曜日:' + (s.fixedDays || 'なし'),
      'メモ:' + (s.note || 'なし'),
    ].join(' / ');
    return 'No.' + s.no + ' ' + s.name + '（' + info + '）\n  ' + s.current.map(cellMark).join(' ');
  }).join('\n');
  const typeLines = work.map(t => codeOf[t.label] + ' = ' + t.label + (t.short && t.short !== t.label ? '（略して「' + t.short + '」）' : '') + (t.dailyGroup ? '（' + t.dailyGroup + 'の人数に数える）' : '（人数に数えない）')).join('\n');
  const r = p.rules || {};

  return [
    '# ' + p.monthKey.replace('-', '年') + '月のシフト下書き',
    '',
    '## 日付（1日〜' + p.days.length + '日）',
    dayLine,
    '',
    '## 入れられるシフト（記号）',
    typeLines,
    '',
    '## 今の状態（左から1日、2日…の順）',
    '記号：・=空き（ここだけ埋めてよい） 休=休み・希望休・法定休日 有=有給 英字=入力済みのシフト',
    staffLines,
    '',
    '## 条件',
    '- 「・」のマスだけを埋める。入力済みのマス（休・有・英字）は絶対に変えない',
    '- 各スタッフの出勤日数（入力済みの英字＋あなたが入れる分）を「今月の目安」の範囲に収める。目安が「指定なし」の人は入れない',
    '- 「決まった曜日」がある人は、その曜日にだけ入れる。メモに「土日祝休」などがあれば守る',
    '- シフトの記号は、基本はその人の「既定シフト」。指定なしなら勤務時間に合うものを選ぶ',
    '- 日ごとのB型の人数（人数に数えるシフトの合計）の目安：平日 ' + (r.needWeekday || '指定なし') + '人、土曜 ' + (r.needSaturday || '指定なし') + '人、日曜・祝日 ' + (r.needSunday || '0') + '人',
    '- 人数が足りない日・多すぎる日が出ないよう、全体のバランスを取る。同じ人の連勤が長くなりすぎないようにする（目安5連勤まで）',
    r.aiNote ? '- いつもの注意：' + r.aiNote : null,
    p.instruction ? '- 今回の指示：' + p.instruction : null,
    '',
    '## 回答のしかた',
    'JSONで返す。例（' + p.days.length + '日の月）：{"rows":[{"no":1,"line":"' + '・・・AA・・AAAA・・AAAA・・AAAA・・AAAA・・AAA'.slice(0, p.days.length) + '"}],"comment":"守れなかった条件や気をつける点を日本語で2〜3文"}',
    '- no はスタッフの No.。line は1日目から' + p.days.length + '日目まで、ちょうど' + p.days.length + '文字',
    '- line には、あなたが新しく入れるシフトの記号だけを書き、それ以外の日（入力済みの日も含む）はすべて「・」にする',
    '- 新しく入れる日がない人は rows に含めなくてよい',
    '- 考えた過程は書かず、結果だけを返す',
  ].filter(x => x !== null).join('\n');
}

function parseJsonLoose_(text) {
  const s = String(text).replace(/^```(?:json)?/m, '').replace(/```\s*$/m, '');
  const a = s.indexOf('{'), b = s.lastIndexOf('}');
  if (a < 0 || b < a) throw new Error('AIの回答を読み取れませんでした');
  return JSON.parse(s.slice(a, b + 1));
}

function saveRule_(key, value) {
  const cur = readRules_().find(r => r.key === key);
  upsertBy_('rules', 'key', { id: cur ? cur.id : Utilities.getUuid(), key, value });
}
