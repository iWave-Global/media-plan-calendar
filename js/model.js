/* Media Plan Calendar – shared data model (works in the browser and in Node) */
(function (root, factory) {
  if (typeof module === 'object' && module.exports) module.exports = factory();
  else root.MPCModel = factory();
})(typeof self !== 'undefined' ? self : this, function () {
  'use strict';

  const CHANNELS = ['Social Media', 'Email Campaign', 'Events', 'Long Videos', 'Short Videos'];

  const STATUSES = [
    { id: 'published', label: 'Published', excel: 'FF92D050' },
    { id: 'pending', label: 'Pending', excel: 'FFFF0000' },
    { id: 'planned', label: 'Planned', excel: null }
  ];

  const TYPES = [
    'Article', 'Case Study', 'Video', 'Event', 'Webinar', 'Press Release', 'Carousel',
    'Product Guide', 'Newsletter', 'Email', 'Paid Campaign', 'Testimonial', 'Repost',
    'Company News', 'Post'
  ];

  const TOPICS = [
    { id: 'RFSoC & SDR', re: /rfsoc|\brf\b|direct rf|\bsdr\b|software defined radio|zu\d{2}dr|\bdfe\b|radio|satcom|ad9207|adc12|multi-tile/i },
    { id: 'AMD Versal', re: /versal|acap/i },
    { id: 'AMD Zynq MPSoC', re: /zynq|ultrascale|mpsoc|\bzu\d+[a-z]{0,2}\b|kintex|virtex|\bamd\b/i },
    { id: 'Altera Agilex', re: /agilex|altera|arria|stratix|\bfpga\b/i },
    { id: 'NXP i.MX', re: /\bnxp\b|i\.?\s?mx\s?\d/i },
    { id: 'MediaTek', re: /mediatek|genio/i },
    { id: 'SmartNIC & Networking', re: /smartnic|\bnic\b|iw-fibre|fibre|\bp4\b|dpdk|[1248]00g\b|\broce|\budp\b|opennic|packet|ethernet|aurora|suricata/i },
    { id: 'Telematics & Automotive', re: /telematics|v2x|\bedr\b|event data recorder|\bcan\b|vehicle|\bev\b|automotive|unece|gptp|\btsn\b|last.mile|truck/i },
    { id: 'Defense & Aerospace', re: /arinc|avionic|mil-std|1553|aerospace|defen[cs]e|3u.?vpx|sosa|radar|electronic warfare|military|mil-grade|space expo|\blca\b/i },
    { id: 'Video & Imaging', re: /streamer|frame grabber|camera|imaging|display|video streaming|colonoscopy|surgery|medical/i },
    { id: 'IP Cores', re: /ip core|\bip\b|controller ip/i },
    { id: 'Quantum & HPC', re: /quantum|super ?computing|\bhpc\b|radio astronomy|telescope|casper/i }
  ];

  function normalizeChannel(label) {
    const s = String(label || '').toLowerCase();
    if (/social/.test(s)) return 'Social Media';
    if (/email|mail/.test(s)) return 'Email Campaign';
    if (/event/.test(s)) return 'Events';
    if (/short|shot/.test(s)) return 'Short Videos';
    if (/video/.test(s)) return 'Long Videos';
    return null;
  }

  function inferType(title, channel) {
    const t = String(title || '');
    if (/paid campaign/i.test(t)) return 'Paid Campaign';
    if (/webin|webiner/i.test(t)) return 'Webinar';
    if (channel === 'Long Videos' || channel === 'Short Videos') return 'Video';
    if (/newsletter/i.test(t)) return 'Newsletter';
    if (channel === 'Email Campaign') return 'Email';
    if (channel === 'Events') return 'Event';
    if (/press release|\bPR\b|announces|announcement|launch/i.test(t)) return 'Press Release';
    if (/case study/i.test(t)) return 'Case Study';
    if (/carousel/i.test(t)) return 'Carousel';
    if (/testimonial/i.test(t)) return 'Testimonial';
    if (/selection guide|portfolio/i.test(t)) return 'Product Guide';
    if (/video|youtube|unboxing|demo/i.test(t)) return 'Video';
    if (/article|artilce|artcile/i.test(t)) return 'Article';
    if (/event|conference|expo|summit|tech ?day|technology day|innovat\w* ?day|computex|symposium|booth|semicon|forum|horizons?|\becs\b|meet iwave|live at|countdown|to go|atg/i.test(t)) return 'Event';
    if (/repost|repsot/i.test(t)) return 'Repost';
    if (/anniversary|outing|award|partner/i.test(t)) return 'Company News';
    return 'Post';
  }

  function inferTopics(title) {
    const t = String(title || '');
    const out = [];
    for (const tp of TOPICS) if (tp.re.test(t)) out.push(tp.id);
    // Zynq regex also matches plain "AMD": drop it when a more specific AMD topic already matched
    if (out.includes('AMD Zynq MPSoC') && (out.includes('AMD Versal')) && !/zynq|ultrascale|mpsoc|\bzu\d/i.test(t)) {
      out.splice(out.indexOf('AMD Zynq MPSoC'), 1);
    }
    return out;
  }

  function statusFromArgb(argb) {
    if (!argb || typeof argb !== 'string') return 'planned';
    const c = argb.toUpperCase().slice(-6);
    if (c === '92D050' || c === '00B050' || c === '70AD47' || c === 'A9D08E') return 'published';
    if (c === 'FF0000' || c === 'C00000') return 'pending';
    return 'planned';
  }

  // ---------- dates ----------
  const MONTHS = ['January', 'February', 'March', 'April', 'May', 'June', 'July', 'August', 'September', 'October', 'November', 'December'];
  const MONTHS_SHORT = MONTHS.map(m => m.slice(0, 3));
  const WEEKDAYS = ['MONDAY', 'TUESDAY', 'WEDNESDAY', 'THURSDAY', 'FRIDAY', 'SATURDAY', 'SUNDAY'];

  const pad = n => String(n).padStart(2, '0');
  const ymd = (y, m, d) => `${y}-${pad(m)}-${pad(d)}`; // m is 1-based
  function parseYmd(s) { const [y, m, d] = s.split('-').map(Number); return new Date(Date.UTC(y, m - 1, d)); }
  function fmtYmd(dt) { return ymd(dt.getUTCFullYear(), dt.getUTCMonth() + 1, dt.getUTCDate()); }
  function addDays(s, n) { const d = parseYmd(s); d.setUTCDate(d.getUTCDate() + n); return fmtYmd(d); }
  function daysInMonth(y, m) { return new Date(Date.UTC(y, m, 0)).getUTCDate(); }
  function mondayIndex(s) { return (parseYmd(s).getUTCDay() + 6) % 7; } // 0 = Monday
  function monthKey(s) { return s.slice(0, 7); }
  function monthLabel(key, short) { const [y, m] = key.split('-').map(Number); return `${(short ? MONTHS_SHORT : MONTHS)[m - 1]} ${y}`; }

  /** Calendar weeks (Monday first) covering a month: array of arrays of 7 YYYY-MM-DD strings */
  function monthGrid(key) {
    const [y, m] = key.split('-').map(Number);
    const first = ymd(y, m, 1);
    let start = addDays(first, -mondayIndex(first));
    const last = ymd(y, m, daysInMonth(y, m));
    const weeks = [];
    while (start <= last) {
      const w = [];
      for (let i = 0; i < 7; i++) w.push(addDays(start, i));
      weeks.push(w);
      start = addDays(start, 7);
    }
    return weeks;
  }

  function hashId(str) {
    let h1 = 0xdeadbeef, h2 = 0x41c6ce57;
    for (let i = 0; i < str.length; i++) {
      const ch = str.charCodeAt(i);
      h1 = Math.imul(h1 ^ ch, 2654435761); h2 = Math.imul(h2 ^ ch, 1597334677);
    }
    h1 = Math.imul(h1 ^ (h1 >>> 16), 2246822507) ^ Math.imul(h2 ^ (h2 >>> 13), 3266489909);
    h2 = Math.imul(h2 ^ (h2 >>> 16), 2246822507) ^ Math.imul(h1 ^ (h1 >>> 13), 3266489909);
    return 'p' + (4294967296 * (2097151 & h2) + (h1 >>> 0)).toString(36);
  }
  function newId() { return 'p' + Date.now().toString(36) + Math.random().toString(36).slice(2, 7); }

  function cleanTitle(s) {
    return String(s).replace(/ /g, ' ').split(/\r?\n/).map(l => l.trim()).filter(Boolean).join(' ').replace(/\s+/g, ' ').trim();
  }
  function extractUrl(s) { const m = String(s).match(/https?:\/\/[^\s"'<>]+/i); return m ? m[0] : ''; }

  return {
    CHANNELS, STATUSES, TYPES, TOPICS, MONTHS, MONTHS_SHORT, WEEKDAYS,
    normalizeChannel, inferType, inferTopics, statusFromArgb,
    pad, ymd, parseYmd, fmtYmd, addDays, daysInMonth, mondayIndex, monthKey, monthLabel, monthGrid,
    hashId, newId, cleanTitle, extractUrl
  };
});
