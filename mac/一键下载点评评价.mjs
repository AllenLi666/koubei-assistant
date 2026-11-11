#!/usr/bin/env node
/**
 * 美团经营宝 · 点评 + 美团评价 一键下载（全部门店）
 *
 * 做四件事：确定日期 → 打开经营宝评价页 → 按页读取评价 → 保存 CSV + JSON
 *
 * 用法：
 *   node 一键下载点评评价.mjs                       # 下载昨天（T-1）
 *   node 一键下载点评评价.mjs --date 2026-11-05     # 下载某一天（也可写 11-05、1105）
 *   node 一键下载点评评价.mjs --date 11-01~11-07    # 下载一段时间（最长 90 天）
 *   node 一键下载点评评价.mjs --date 近7天          # 最近 7 天（截至昨天）
 *   node 一键下载点评评价.mjs --platform dp        # 只下点评（默认点评 + 美团一起）
 *   node 一键下载点评评价.mjs --platform mt        # 只下美团
 *   node 一键下载点评评价.mjs --out ~/Desktop      # 指定保存目录
 *   node 一键下载点评评价.mjs --dry-run            # 只看会下载什么，不动手
 *
 * 前置（和淘宝闪购账单脚本一样）：
 *   Chrome 已开启远程调试（chrome://inspect/#remote-debugging 勾选
 *   Allow remote debugging for this browser instance），且在 Chrome 里已登录美团经营宝。
 *
 * 只读取评价，不回复、不投诉、不修改任何数据。
 */

import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import { execFile } from 'node:child_process';
import { pathToFileURL } from 'node:url';

const PROXY = process.env.CDP_PROXY_PORT ? `http://127.0.0.1:${process.env.CDP_PROXY_PORT}` : 'http://127.0.0.1:3456';
const PAGE_URL = 'https://ecom.meituan.com/emis/evaluation/poi';
const SKILL = path.join(os.homedir(), '.workbuddy', 'skills', 'web-access');
const CHECK_DEPS = path.join(SKILL, 'scripts', 'check-deps.mjs');

const PAGE_SIZE = 50;      // 每页条数
const PAGE_GAP_MS = 1500;  // 翻页间隔，放慢一点，避免给平台造成压力
const MAX_PAGES = 200;     // 安全上限

const T0 = Date.now();
const log = (...a) => console.log(`[${new Date().toLocaleTimeString('zh-CN', { hour12: false })}]`, ...a);
const sleep = (ms) => new Promise((r) => setTimeout(r, ms));
const pad = (n) => String(n).padStart(2, '0');
const ymd = (d) => `${d.getFullYear()}-${pad(d.getMonth() + 1)}-${pad(d.getDate())}`;
const addDays = (d, n) => new Date(d.getFullYear(), d.getMonth(), d.getDate() + n);

// ---------- 参数 ----------
function parseArgs(argv) {
  const o = { date: null, platform: 'all', dryRun: false, out: path.join(os.homedir(), 'Downloads', '点评美团评价') };
  for (let i = 0; i < argv.length; i++) {
    const a = argv[i];
    if (a === '--date' || a === '-d') o.date = argv[++i];
    else if (a === '--platform' || a === '-p') o.platform = argv[++i];
    else if (a === '--out' || a === '-o') o.out = argv[++i].replace(/^~(?=$|\/)/, os.homedir());
    else if (a === '--dry-run') o.dryRun = true;
    else if (a === '--help' || a === '-h') { console.log(fs.readFileSync(new URL(import.meta.url), 'utf8').split('*/')[0]); process.exit(0); }
  }
  return o;
}

// 解析单个日期：2026-11-05 / 2026/11/05 / 20261105 / 11-05 / 11月5日 / 1105 / 昨天 / 前天 / 今天
function parseOneDate(s, now) {
  s = String(s).trim();
  const today = new Date(now.getFullYear(), now.getMonth(), now.getDate());
  if (/^(昨天|昨日)$/.test(s)) return addDays(today, -1);
  if (/^前天$/.test(s)) return addDays(today, -2);
  if (/^(今天|今日)$/.test(s)) return today;

  let y, m, d, mt;
  if ((mt = /^(\d{4})[-/.年](\d{1,2})[-/.月](\d{1,2})日?$/.exec(s))) { y = +mt[1]; m = +mt[2]; d = +mt[3]; }
  else if ((mt = /^(\d{4})(\d{2})(\d{2})$/.exec(s))) { y = +mt[1]; m = +mt[2]; d = +mt[3]; }
  else if ((mt = /^(\d{1,2})[-/.月](\d{1,2})日?$/.exec(s))) { y = today.getFullYear(); m = +mt[1]; d = +mt[2]; }
  else if ((mt = /^(\d{2})(\d{2})$/.exec(s))) { y = today.getFullYear(); m = +mt[1]; d = +mt[2]; }
  else throw new Error(`看不懂「${s}」这个日期。可以写成：2026-11-05／11-05／1105／昨天`);

  const dt = new Date(y, m - 1, d);
  if (dt.getMonth() !== m - 1 || dt.getDate() !== d) throw new Error(`「${s}」不是有效日期`);
  // 只写了月日、且比今天晚 → 认为是去年
  if (!/^\d{4}/.test(s) && dt > today) return new Date(y - 1, m - 1, d);
  return dt;
}

function resolveRange(input, nowInput) {
  const now = nowInput || new Date();
  const today = new Date(now.getFullYear(), now.getMonth(), now.getDate());
  const yesterday = addDays(today, -1);
  let begin, end;
  const s = input ? String(input).replace(/\s+/g, '') : '';

  if (!s) { begin = end = yesterday; }
  else if (/^(近|最近)(\d{1,2})天$/.test(s)) {
    const n = Number(/(\d{1,2})/.exec(s)[1]);
    if (n < 1) throw new Error('天数至少为 1');
    end = yesterday; begin = addDays(yesterday, -(n - 1));
  } else if (/[~～至到]|--/.test(s)) {
    const [a, b] = s.split(/~|～|至|到|--/);
    begin = parseOneDate(a, now); end = parseOneDate(b, now);
  } else {
    begin = end = parseOneDate(s, now);
  }

  if (begin > end) [begin, end] = [end, begin];
  if (begin > today) throw new Error(`${ymd(begin)} 还没到，没有评价可下载`);
  const span = Math.round((end - begin) / 86400000) + 1;
  if (span > 90) throw new Error(`单次最多查 90 天，当前 ${span} 天，请分段下载`);

  return {
    begin: ymd(begin),
    end: ymd(end),
    label: ymd(begin) === ymd(end) ? ymd(begin) : `${ymd(begin)}_至_${ymd(end)}`,
    includesToday: end >= today,
  };
}

// ---------- CDP（与淘宝闪购脚本相同的浏览器连接方式） ----------
async function http(url, opts) {
  const r = await fetch(url, { ...opts, signal: AbortSignal.timeout(opts?.timeout || 30000) });
  const t = await r.text();
  try { return JSON.parse(t); } catch { return t; }
}

async function evalIn(target, code) {
  const r = await http(`${PROXY}/eval?target=${target}`, { method: 'POST', body: code, timeout: 60000 });
  if (r && r.error) throw new Error(`页面执行出错：${r.error}`);
  return r && typeof r === 'object' ? r.value : r;
}

async function ensureProxy() {
  const h = await http(`${PROXY}/health`).catch(() => null);
  if (h?.status === 'ok' && h.connected) return;
  log('浏览器连接未就绪，正在尝试连接…');
  await new Promise((res) => {
    execFile(process.execPath, [CHECK_DEPS], { cwd: SKILL }, (err, stdout) => {
      if (stdout) process.stdout.write(stdout.split('\n').filter((l) => l.trim()).map((l) => '  ' + l).join('\n') + '\n');
      res();
    });
  });
  const h2 = await http(`${PROXY}/health`).catch(() => null);
  if (!(h2?.status === 'ok' && h2.connected)) {
    throw new Error(
      '无法连接 Chrome。请确认：\n' +
      '  1) Chrome 已打开；\n' +
      '  2) 地址栏访问 chrome://inspect/#remote-debugging，勾选\n' +
      '     "Allow remote debugging for this browser instance"；\n' +
      '  3) 勾选后需要 Cmd+Q 完全退出 Chrome 再重开。'
    );
  }
}

// ---------- 页面内代码 ----------
// 在经营宝页面里发请求：美团安全组件会自动给请求加签名，所以必须在页面内发。
// 请求是异步的，结果放在 window.__DP.res[key]，Node 端轮询读取。
const BOOT_JS = `(function(){
  var href = location.href;
  if (/login|passport|bizaccount/.test(href)) return JSON.stringify({ ok:false, reason:'login', href:href });
  if (document.readyState !== 'complete') return JSON.stringify({ ok:false, reason:'loading', href:href });

  function clean(html){
    return String(html || '')
      .replace(/<img[^>]*>/gi, '')
      .replace(/<br\\s*\\/?>/gi, '\\n')
      .replace(/<[^>]+>/g, '')
      .replace(/&nbsp;/g, ' ').replace(/&lt;/g, '<').replace(/&gt;/g, '>')
      .replace(/&quot;/g, '"').replace(/&#39;/g, "'").replace(/&amp;/g, '&')
      .replace(/[ \\t]+\\n/g, '\\n').trim();
  }
  function slim(f){
    var sub = {};
    (f.subScoreList || []).forEach(function(s){ sub[s.name] = s.score; });
    var rep = (f.merchantReplyList && f.merchantReplyList[0]) || (f.replyList && f.replyList[0]) || null;
    return {
      评价ID: f.feedbackId,
      平台: f.platform === 1 ? '点评' : (f.platform === 0 ? '美团' : String(f.platform)),
      门店ID: f.poiId,
      门店: f.poiName || '',
      城市: f.city || '',
      评价时间: f.feedbackTime || '',
      时间戳: f.addTime || null,
      星级: f.accurateScore != null ? f.accurateScore : f.score,
      口味: sub['口味'] || '',
      环境: sub['环境'] || '',
      服务: sub['服务'] || '',
      性价比: sub['性价比'] || '',
      来源: f.feedbackSource || f.sourceDesc || '',
      团购: f.dealName || '',
      回头客: !!f.returnedCustomer,
      已回复: !!(f.hasBizReplyed || (f.merchantReplyList || []).length || (f.replyList || []).length),
      商家回复: rep ? clean(rep.content) : '',
      图片数: (f.pictures || []).length,
      视频数: (f.videos || []).length,
      差评标签: (f.badTags || []).map(function(t){ return typeof t === 'string' ? t : (t.name || t.tagName || ''); }).filter(Boolean).join('、'),
      评价内容: clean(f.content)
    };
  }

  window.__DP = { res: {} };
  window.__DP.call = function(key, body){
    window.__DP.res[key] = null;
    var x = new XMLHttpRequest();
    x.open('POST', '/emis/gw/rpc/TFeedBackDownloadPCService/getFeedbackListV2?_tm=' + Date.now() + '&yodaReady=h5&csecplatform=4&csecversion=4.3.0');
    x.setRequestHeader('Content-Type', 'application/json');
    x.onload = function(){
      var out;
      try {
        var r = JSON.parse(x.responseText);
        var d = r && r.data && r.data.data;
        if (d && Array.isArray(d.feedbacks)) out = { ok:true, total:d.total, list:d.feedbacks.map(slim) };
        else out = { ok:false, status:x.status, msg:(x.responseText || '').slice(0, 300) };
      } catch (e) { out = { ok:false, status:x.status, msg:'响应解析失败：' + (x.responseText || '').slice(0, 200) }; }
      window.__DP.res[key] = JSON.stringify(out);
    };
    x.onerror = function(){ window.__DP.res[key] = JSON.stringify({ ok:false, status:0, msg:'网络错误' }); };
    x.send(JSON.stringify(body));
    return 'sent';
  };
  return JSON.stringify({ ok:true, href:href });
})()`;

async function fetchPage(tab, body, key) {
  await evalIn(tab, `window.__DP.call(${JSON.stringify(key)}, ${JSON.stringify(body)})`);
  for (let i = 0; i < 60; i++) {
    await sleep(500);
    const v = await evalIn(tab, `window.__DP && window.__DP.res[${JSON.stringify(key)}]`);
    if (typeof v === 'string' && v) {
      await evalIn(tab, `(function(){ delete window.__DP.res[${JSON.stringify(key)}]; return 'ok'; })()`);
      return JSON.parse(v);
    }
  }
  return { ok: false, msg: '等待接口返回超时（30 秒）' };
}

// ---------- 保存 ----------
const CSV_COLS = ['评价ID', '平台', '门店', '门店ID', '城市', '评价时间', '星级', '口味', '环境', '服务', '性价比', '来源', '团购', '回头客', '已回复', '商家回复', '图片数', '视频数', '差评标签', '评价内容'];

function toCsv(rows) {
  const esc = (v) => {
    if (v === true) v = '是';
    else if (v === false) v = '否';
    else if (v == null) v = '';
    v = String(v);
    return /[",\n\r]/.test(v) ? `"${v.replace(/"/g, '""')}"` : v;
  };
  return '\uFEFF' + [CSV_COLS.join(','), ...rows.map((r) => CSV_COLS.map((c) => esc(r[c])).join(','))].join('\r\n') + '\r\n';
}

function writeAtomic(file, content) {
  fs.mkdirSync(path.dirname(file), { recursive: true });
  const tmp = file + '.part';
  fs.writeFileSync(tmp, content);
  fs.renameSync(tmp, file);
}

// ---------- 主流程 ----------
async function main() {
  const opt = parseArgs(process.argv.slice(2));
  const range = resolveRange(opt.date);
  const platform = opt.platform === 'dp' ? [1] : opt.platform === 'mt' ? [0] : [0, 1];
  const platName = platform.length === 2 ? '点评美团' : platform[0] === 1 ? '点评' : '美团';

  log(`下载范围：${range.begin} ~ ${range.end}　平台：${platName}　门店：全部`);
  if (range.includesToday) log('提示：包含今天，今天的评价还在增加，数据不完整。');
  if (opt.dryRun) { log('--dry-run：仅预览，不访问后台。'); return; }

  await ensureProxy();

  log('打开经营宝评价页…');
  const { targetId: tab } = await http(`${PROXY}/new`, { method: 'POST', body: PAGE_URL, timeout: 60000 });
  if (!tab) throw new Error('无法创建标签页');

  try {
    // 1) 等页面就绪、确认已登录
    let boot = null;
    for (let i = 0; i < 40; i++) {
      await sleep(1000);
      try {
        boot = JSON.parse(await evalIn(tab, BOOT_JS));
        if (boot.ok || boot.reason === 'login') break;
      } catch { /* 页面还在加载 */ }
    }
    if (boot?.reason === 'login') throw new Error('经营宝未登录或登录已过期。请在 Chrome 里打开 ecom.meituan.com 登录后重跑。');
    if (!boot?.ok) throw new Error('评价页加载超时，请检查网络后重跑。');
    await sleep(2500); // 等页面安全组件初始化完成
    log('已就绪，开始读取评价…');

    // 2) 按天逐日读取，每天内逐页读取
    //    （平台接口在“范围包含今天”时会漏掉之前的日期，逐日查询可避免）
    const base = {
      pageSize: PAGE_SIZE, platform,
      stars: ['0.5', '1', '1.5', '2', '2.5', '3', '3.5', '4', '4.5', '5'],
      referTag: [3, 1], poiIds: ['-1'], sources: [],
      timeType: 'custom', dealIds: [],
    };
    const days = [];
    for (let d = new Date(range.begin + 'T00:00:00'); ymd(d) <= range.end; d = addDays(d, 1)) days.push(ymd(d));

    const seen = new Map();
    let total = 0;
    for (const day of days) {
      let dayTotal = null;
      const before = seen.size;
      for (let page = 1; page <= MAX_PAGES; page++) {
        const body = { ...base, startDate: day, endDate: day, pageNo: page };
        let res = await fetchPage(tab, body, `${day}p${page}`);
        if (!res.ok) {
          log(`${day} 第 ${page} 页读取失败（${res.msg || res.status}），5 秒后重试一次…`);
          await sleep(5000);
          res = await fetchPage(tab, body, `${day}p${page}r`);
          if (!res.ok) throw new Error(`${day} 第 ${page} 页读取失败：${res.msg || res.status}`);
        }
        if (dayTotal == null) dayTotal = res.total || 0;
        for (const r of res.list) seen.set(r.评价ID, r);
        if (!res.list.length || seen.size - before >= dayTotal) break;
        await sleep(PAGE_GAP_MS);
      }
      total += dayTotal || 0;
      const got = seen.size - before;
      log(`${day}：${got} 条${got < dayTotal ? `（⚠ 平台显示 ${dayTotal} 条）` : ''}`);
      if (days.length > 1) await sleep(PAGE_GAP_MS);
    }

    const rows = [...seen.values()].sort((a, b) => (a.时间戳 || 0) - (b.时间戳 || 0));
    log(`合计 ${rows.length} 条（平台显示 ${total} 条）`);
    if (rows.length < total) log(`⚠ 实际取到 ${rows.length} 条，少于平台显示的 ${total} 条，可稍后重跑核对。`);

    // 3) 保存
    const base_ = path.join(opt.out, `${platName}评价_${range.label}`);
    writeAtomic(base_ + '.csv', toCsv(rows));
    writeAtomic(base_ + '.json', JSON.stringify({
      下载时间: new Date().toISOString(), 开始日期: range.begin, 结束日期: range.end,
      平台: platName, 平台显示总数: total, 实际条数: rows.length, 评价: rows,
    }, null, 2));

    // 4) 简要统计
    const low = rows.filter((r) => Number(r.星级) <= 3).length;
    const unreplied = rows.filter((r) => !r.已回复).length;
    const stores = new Set(rows.map((r) => r.门店)).size;
    log(`✓ 已保存：${base_}.csv（${rows.length} 条，${stores} 家门店）`);
    const dp = rows.filter((r) => r.平台 === '点评').length;
    const mt = rows.filter((r) => r.平台 === '美团').length;
    log(`  点评 ${dp} 条，美团 ${mt} 条`);
    log(`  其中 3 星及以下 ${low} 条，未回复 ${unreplied} 条`);
    log(`耗时 ${((Date.now() - T0) / 1000).toFixed(0)} 秒`);
  } finally {
    await http(`${PROXY}/close?target=${tab}`).catch(() => {});
  }
}

if (process.argv[1] && pathToFileURL(process.argv[1]).href === import.meta.url) {
  main().catch((e) => {
    console.error('');
    console.error('✗ ' + (e?.message || e));
    process.exit(1);
  });
}

export { resolveRange, parseOneDate, toCsv, BOOT_JS };
