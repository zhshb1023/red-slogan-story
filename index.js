/**
 * 红色标语故事机 — a DSH bundle that turns one red slogan into a
 * story-chain deck (16:9) with a verifiable sources slide.
 *
 * Host side: two tools and one runtime skill.
 *  - red_slogan_lookup: match the built-in evidence corpus or return a research checklist.
 *  - red_slogan_deck:   validate evidence, build the story JSON, render the PPTX.
 *
 * Rendering is delegated to scripts/render_deck.py (python-pptx). Nothing leaves
 * the machine except what the agent itself searches.
 */
import { spawn, spawnSync } from 'node:child_process'
import { existsSync, mkdirSync, readFileSync, writeFileSync } from 'node:fs'
import { homedir } from 'node:os'
import { dirname, join, resolve } from 'node:path'
import { fileURLToPath } from 'node:url'

const PKG_DIR = dirname(fileURLToPath(import.meta.url))
const CORPUS_PATH = join(PKG_DIR, 'data', 'slogans.json')
const RENDERER_PATH = join(PKG_DIR, 'scripts', 'render_deck.py')
const SKILL_PATH = join(PKG_DIR, 'skill', 'red-slogan-story.md')

export const name = 'red-slogan-story'
export const inject = ['tools', 'skills', 'workingDirectory']

function loadCorpus() {
  try {
    return JSON.parse(readFileSync(CORPUS_PATH, 'utf8'))
  } catch (error) {
    return { version: 0, slogans: [], error: String(error) }
  }
}

const CORPUS = loadCorpus()

function loadSkillBody() {
  try {
    return readFileSync(SKILL_PATH, 'utf8')
  } catch (error) {
    return '# 红色标语故事机\n\n（技能正文缺失：' + String(error) + '）'
  }
}

const PUNCT = /[《》〈〉「」【】“”‘’"'`，。！？、,.!?;；:：\s·—－\-_/\\]/g

function normalizeSlogan(text) {
  return String(text ?? '').replace(PUNCT, '').trim()
}

function findEntry(slogan) {
  const target = normalizeSlogan(slogan)
  if (!target) return undefined
  const entries = Array.isArray(CORPUS.slogans) ? CORPUS.slogans : []
  const exact = entries.find(entry => normalizeSlogan(entry.text) === target
    || (entry.aliases ?? []).some(alias => normalizeSlogan(alias) === target))
  if (exact) return { entry: exact, match: 'exact' }
  const partial = entries.find(entry => {
    const base = normalizeSlogan(entry.text)
    return base.includes(target) || target.includes(base)
  })
  if (partial) return { entry: partial, match: 'partial' }
  return undefined
}

function slugify(text) {
  const clean = String(text ?? '').replace(PUNCT, '').slice(0, 18)
  return clean || '红色标语'
}

function stamp(date = new Date()) {
  const p = n => String(n).padStart(2, '0')
  return `${date.getFullYear()}${p(date.getMonth() + 1)}${p(date.getDate())}-${p(date.getHours())}${p(date.getMinutes())}`
}

function toStringList(value) {
  if (Array.isArray(value)) return value.filter(item => typeof item === 'string' && item.trim()).map(item => item.trim())
  if (typeof value === 'string' && value.trim()) return [value.trim()]
  return []
}

function cleanSources(sources) {
  if (!Array.isArray(sources)) return []
  return sources.map((src, index) => ({
    no: Number.isFinite(Number(src.no)) ? Number(src.no) : index + 1,
    name: String(src.name ?? '').trim(),
    author: String(src.author ?? src.publisher ?? '').trim(),
    info: String(src.info ?? src.publisher ?? '').trim(),
    url: String(src.url ?? '').trim(),
    locator: String(src.locator ?? src.page ?? '').trim(),
    quote: String(src.quote ?? '').trim(),
  })).filter(src => src.name)
}

function sourceProblems(sources) {
  const problems = []
  sources.forEach((src, index) => {
    const label = `第 ${index + 1} 条史料（${src.name || '无名'}）`
    if (!src.name) problems.push(`${label} 缺少名称`)
    if (!src.info && !src.url) problems.push(`${label} 缺少出版信息或权威链接`)
    if (!src.locator) problems.push(`${label} 缺少引用定位（页码/段落/篇目）`)
    if (!src.quote) problems.push(`${label} 缺少引文原文`)
  })
  return problems
}

function mergeStory(entry, overrides) {
  const story = {
    slogan: overrides.slogan || entry.text,
    subtitle: overrides.subtitle || entry.subtitle || [entry.era, entry.place].filter(Boolean).join(' · '),
    tagline: overrides.tagline || entry.tagline,
    wallNote: entry.wallNote,
    chainQuote: overrides.chainQuote || entry.chainQuote,
    acts: Array.isArray(overrides.acts) && overrides.acts.length > 0 ? overrides.acts : entry.acts,
    factsTable: Array.isArray(overrides.factsTable) && overrides.factsTable.length > 0 ? overrides.factsTable : entry.factsTable,
    factsNote: overrides.factsNote || entry.factsNote,
    insight: overrides.insight || entry.insight,
    inheritance: overrides.inheritance || entry.inheritance,
    sources: overrides.sources && overrides.sources.length > 0 ? overrides.sources : entry.sources,
    closing: { ...(entry.closing ?? {}), ...(overrides.closing ?? {}) },
    meta: {
      team: overrides.team || entry.meta?.team || '字里行间',
      date: overrides.date || entry.meta?.date || `${new Date().getFullYear()}年${new Date().getMonth() + 1}月`,
      footer: overrides.footer || entry.meta?.footer || '红色标语故事链 · 字里行间',
      sourceNote: overrides.sourceNote || entry.meta?.sourceNote || '',
    },
    notes: { ...(entry.notes ?? {}), ...(overrides.notes ?? {}) },
    caution: entry.caution,
  }
  if (story.closing && story.closing.aiNote === undefined) {
    story.closing.aiNote = '本 PPT 由 DSH 插件「红色标语故事机」自动生成；史料逐条可核验，见“史料出处”页。'
  }
  return story
}

function genericStory(slogan, sources, overrides) {
  const claims = sources.map((src, index) => ({
    no: index + 1,
    name: src.name,
    quote: src.quote,
    locator: src.locator,
  }))
  const acts = (Array.isArray(overrides.acts) && overrides.acts.length > 0 ? overrides.acts : claims.map((claim, index) => ({
    no: String(index + 1).padStart(2, '0'),
    title: claim.name,
    kicker: `史料 ${claim.no} · 可核验事实`,
    summary: claim.quote,
    body: [claim.quote],
    facts: [['出处', claim.locator || claim.name]],
    quote: claim.quote,
    quoteSource: `史料${claim.no} · ${claim.locator || ''}`.trim(),
    sourceIds: [claim.no],
  }))).map((act, index) => ({
    ...act,
    no: act.no || String(index + 1).padStart(2, '0'),
    body: toStringList(act.body),
    facts: Array.isArray(act.facts) ? act.facts : [],
  }))
  return {
    slogan,
    subtitle: overrides.subtitle || `史料核查版 · 共 ${sources.length} 条来源`,
    tagline: overrides.tagline || '这条标语暂未收录在内置史料库。\n以下内容逐条来自已核验的史料，不做推断。',
    wallNote: '文献里的句子，也站得住',
    chainQuote: overrides.chainQuote || '未经查证的话不写进 PPT：宁可少讲，不讲错。',
    acts,
    factsTable: Array.isArray(overrides.factsTable) ? overrides.factsTable : [],
    factsNote: overrides.factsNote || '口径：以上为史料原文与出处，故事线的阐释部分由作者另行撰写。',
    insight: overrides.insight || {
      title: '这条标语的分量',
      lead: '史料已就位，阐释仍需作者完成。',
      points: [
        { word: '证', text: '每条内容都标注了来源与定位。' },
        { word: '慎', text: '没有来源的推断不写进 PPT。' },
        { word: '真', text: '故事链可以讲得动听，但事实必须可核。' },
      ],
    },
    inheritance: overrides.inheritance,
    sources,
    closing: {
      kicker: '字 里 行 间',
      line: '字里行间，见初心',
      sub: '未经查证的话，不写进 PPT。',
      ...overrides.closing,
      aiNote: '本 PPT 由 DSH 插件「红色标语故事机」生成；史料来自联网查证，见“史料出处”页。',
    },
    meta: {
      team: overrides.team || '字里行间',
      date: overrides.date || `${new Date().getFullYear()}年${new Date().getMonth() + 1}月`,
      footer: overrides.footer || '红色标语故事链 · 字里行间',
      sourceNote: overrides.sourceNote || '史料来自公开出版物、纪念馆释文与官方媒体；未核到页码的只写篇目或段落，不编页码。',
    },
    notes: overrides.notes || {},
  }
}

const PY_CANDIDATES = () => [
  process.env.DSH_RED_SLOGAN_PYTHON,
  process.env.DSH_PYTHON,
  join(homedir(), '.dsh', 'dsh-runtimes', 'dsh-primary-runtime', 'dependencies', 'python', 'python.exe'),
  'python',
  'python3',
  'py',
].filter(candidate => typeof candidate === 'string' && candidate.length > 0)

function probePython(candidate) {
  try {
    const result = spawnSync(candidate, ['-c', 'import pptx; print(pptx.__version__)'], {
      encoding: 'utf8',
      timeout: 20000,
      windowsHide: true,
    })
    if (result.status === 0 && String(result.stdout).trim().length > 0) {
      return { path: candidate, version: String(result.stdout).trim() }
    }
    return { path: candidate, error: (result.stderr || result.error?.message || 'python-pptx 不可用').toString().trim().slice(0, 300) }
  } catch (error) {
    return { path: candidate, error: String(error).slice(0, 300) }
  }
}

function* pythonCandidates(config) {
  if (config.pythonPath) yield config.pythonPath
  for (const candidate of PY_CANDIDATES()) yield candidate
}

function resolvePython(config) {
  const tried = []
  for (const candidate of pythonCandidates(config)) {
    if (candidate !== 'python' && candidate !== 'python3' && candidate !== 'py' && !existsSync(candidate)) {
      tried.push({ path: candidate, error: '文件不存在' })
      continue
    }
    const probe = probePython(candidate)
    tried.push(probe)
    if (probe.version) return { python: probe.path, version: probe.version, tried }
  }
  return { python: undefined, tried }
}

function run(cmd, args, options) {
  return new Promise((resolvePromise, reject) => {
    const child = spawn(cmd, args, { cwd: options.cwd, windowsHide: true, env: process.env })
    let stdout = ''
    let stderr = ''
    let settled = false
    const onAbort = () => {
      if (!settled) {
        child.kill()
        settled = true
        reject(new Error('aborted'))
      }
    }
    options.signal?.addEventListener('abort', onAbort, { once: true })
    child.stdout?.on('data', chunk => { stdout += chunk })
    child.stderr?.on('data', chunk => { stderr += chunk })
    child.on('error', error => {
      options.signal?.removeEventListener('abort', onAbort)
      if (!settled) { settled = true; reject(error) }
    })
    child.on('close', code => {
      options.signal?.removeEventListener('abort', onAbort)
      if (settled) return
      settled = true
      if (code === 0) resolvePromise({ stdout, stderr })
      else reject(new Error(`renderer exited with ${code}: ${stderr.trim().slice(0, 800)}`))
    })
  })
}

function pickStoryFields(args) {
  const pick = {}
  for (const key of ['subtitle', 'tagline', 'chainQuote', 'factsNote', 'team', 'date', 'footer', 'sourceNote']) {
    if (typeof args[key] === 'string' && args[key].trim()) pick[key] = args[key].trim()
  }
  for (const key of ['acts', 'factsTable', 'insight', 'inheritance', 'closing', 'notes', 'sources']) {
    if (args[key] !== undefined) pick[key] = args[key]
  }
  return pick
}

function sanitizeStory(story) {
  const acts = (story.acts ?? []).slice(0, 6).map((act, index) => ({
    no: String(act.no ?? index + 1).padStart(2, '0'),
    title: String(act.title ?? `第 ${index + 1} 幕`),
    kicker: String(act.kicker ?? ''),
    summary: String(act.summary ?? ''),
    body: toStringList(act.body),
    facts: Array.isArray(act.facts)
      ? act.facts.filter(pair => Array.isArray(pair) && pair.length >= 2).map(pair => [String(pair[0]), String(pair[1])])
      : [],
    quote: String(act.quote ?? ''),
    quoteSource: String(act.quoteSource ?? ''),
    sourceIds: Array.isArray(act.sourceIds) ? act.sourceIds.map(Number).filter(Number.isFinite) : [],
    note: String(act.note ?? ''),
  }))
  const insight = story.insight && typeof story.insight === 'object'
    ? {
        title: String(story.insight.title ?? '精神内核'),
        lead: String(story.insight.lead ?? ''),
        points: Array.isArray(story.insight.points)
          ? story.insight.points.slice(0, 3).map(p => ({ word: String(p.word ?? ''), text: String(p.text ?? '') }))
          : [],
        tail: String(story.insight.tail ?? ''),
      }
    : undefined
  const inheritance = story.inheritance && typeof story.inheritance === 'object'
    ? {
        kicker: String(story.inheritance.kicker ?? '传 承'),
        title: String(story.inheritance.title ?? ''),
        body: toStringList(story.inheritance.body),
        label: String(story.inheritance.label ?? '今 天'),
        highlight: String(story.inheritance.highlight ?? ''),
        quote: String(story.inheritance.quote ?? ''),
        timeline: Array.isArray(story.inheritance.timeline)
          ? story.inheritance.timeline.map(t => ({ year: String(t.year ?? ''), label: String(t.label ?? '') }))
          : [],
      }
    : undefined
  return { ...story, acts, insight, inheritance }
}

function withRealNewlines(value) {
  if (typeof value === 'string') return value.replace(/\\n/g, '\n')
  if (Array.isArray(value)) return value.map(withRealNewlines)
  if (value !== null && typeof value === 'object') {
    const out = {}
    for (const [key, item] of Object.entries(value)) out[key] = withRealNewlines(item)
    return out
  }
  return value
}

function buildMarkdown(story, meta) {
  const lines = [`# ${story.slogan} · 故事链讲稿`, '']
  lines.push(`> ${(story.tagline || '').replace(/\n/g, ' ')}`)
  lines.push('')
  lines.push(`- 生成时间：${new Date().toLocaleString('zh-CN', { hour12: false })}`)
  lines.push(`- 史料条数：${story.sources.length}`)
  if (meta.matched) lines.push(`- 史料来源：内置权威史料库（${meta.entryId}）`)
  else lines.push('- 史料来源：联网查证后人工提交')
  lines.push('')
  lines.push('## 一、故事链')
  for (const act of story.acts) {
    lines.push('')
    lines.push(`### ${act.no} ${act.title}`)
    for (const para of act.body) lines.push('', para)
    if (act.quote) lines.push('', `> ${act.quote}`, `> — ${act.quoteSource}`)
    if (act.facts.length) {
      lines.push('')
      for (const [label, value] of act.facts) lines.push(`- ${label}：${value}`)
    }
  }
  if (story.insight?.points?.length) {
    lines.push('', '## 二、精神内核')
    if (story.insight.lead) lines.push('', story.insight.lead)
    for (const point of story.insight.points) lines.push('', `- **${point.word}**：${point.text}`)
    if (story.insight.tail) lines.push('', `> ${story.insight.tail}`)
  }
  if (story.inheritance) {
    lines.push('', '## 三、传承')
    for (const para of story.inheritance.body) lines.push('', para)
  }
  lines.push('', '## 四、史料出处')
  lines.push('', '| # | 名称 | 编著者/提供方 | 出版信息或权威链接 | 引用定位 | 引文 |')
  lines.push('|---|---|---|---|---|---|')
  for (const src of story.sources) {
    const link = src.url ? `${src.info ? src.info + ' ' : ''}${src.url}` : src.info
    lines.push(`| ${src.no} | ${src.name} | ${src.author} | ${link} | ${src.locator} | ${(src.quote || '').replace(/\|/g, '｜')} |`)
  }
  lines.push('', '## 五、演讲备注')
  for (const [key, value] of Object.entries(story.notes || {})) {
    if (value) lines.push('', `- **${key}**：${value}`)
  }
  lines.push('')
  return lines.join('\n')
}

function textRender(lines) {
  return [{ type: 'text', text: lines.join('\n') }]
}

export function apply(ctx, config = {}) {
  let pythonCache

  const getPython = () => {
    if (pythonCache === undefined) pythonCache = resolvePython(config)
    return pythonCache
  }

  const lookupTool = {
    name: 'red_slogan_lookup',
    description: '查证一条红色标语的史实线索。命中内置权威史料库时，返回可直接使用的标语原文、年代、地点、载体、史实卡与出处清单；未命中时返回检索清单与权威来源白名单，供联网查证。'
      + '生成标语故事 PPT 前先调用本工具；若返回 matched=false，请按 checklist 用联网检索补齐 3 条以上来源，再把 sources 传给 red_slogan_deck。',
    parameters: {
      slogan: { type: 'string', required: true, description: '红色标语或口号原文，可带书名号、引号。' },
    },
    output: {
      schema: {
        type: 'object', additionalProperties: false,
        required: ['ok', 'matched', 'slogan', 'canonical', 'era', 'place', 'carrier', 'caution', 'sourceCount', 'sources', 'facts', 'checklist', 'guidance', 'next'],
        properties: {
          ok: { type: 'boolean' },
          matched: { type: 'boolean' },
          slogan: { type: 'string' },
          canonical: { type: 'string' },
          era: { type: 'string' },
          place: { type: 'string' },
          carrier: { type: 'string' },
          caution: { type: 'string' },
          sourceCount: { type: 'integer' },
          sources: {
            type: 'array',
            items: {
              type: 'object', additionalProperties: false,
              required: ['no', 'name', 'author', 'info', 'url', 'locator', 'quote'],
              properties: {
                no: { type: 'integer' },
                name: { type: 'string' },
                author: { type: 'string' },
                info: { type: 'string' },
                url: { type: 'string' },
                locator: { type: 'string' },
                quote: { type: 'string' },
              },
            },
          },
          facts: {
            type: 'array',
            items: {
              type: 'object', additionalProperties: false,
              required: ['label', 'value'],
              properties: {
                label: { type: 'string' },
                value: { type: 'string' },
              },
            },
          },
          checklist: { type: 'array', items: { type: 'string' } },
          guidance: { type: 'string' },
          next: { type: 'string' },
        },
      },
      render: (_args, value) => {
        const lines = [`【红色标语查证】${value.slogan}`]
        if (value.matched) {
          lines.push(`命中内置史料库：${value.canonical}`)
          lines.push(`坐标：${value.era} · ${value.place} · 载体：${value.carrier}`)
          lines.push(`史料 ${value.sourceCount} 条，可直接调用 red_slogan_deck 出片。`)
          if (value.caution) lines.push(`口径提示：${value.caution}`)
          for (const src of value.sources) lines.push(`  [${src.no}] ${src.name} — ${src.author} ${src.info} ${src.url}`.trim())
        } else {
          lines.push('内置史料库未收录，需联网查证。')
          for (const item of value.checklist) lines.push(`  - ${item}`)
        }
        return textRender(lines)
      },
    },
    async execute(args) {
      const slogan = String(args.slogan ?? '').trim()
      if (!slogan) throw new Error('slogan 不能为空')
      const hit = findEntry(slogan)
      if (hit) {
        const entry = hit.entry
        const sources = cleanSources(entry.sources)
        const facts = []
        for (const act of entry.acts ?? []) {
          for (const [label, value] of act.facts ?? []) facts.push({ label: String(label), value: String(value) })
        }
        return {
          ok: true,
          matched: true,
          slogan,
          canonical: entry.text,
          era: entry.era ?? '',
          place: entry.place ?? '',
          carrier: entry.carrier ?? '',
          caution: entry.caution ?? '',
          sourceCount: sources.length,
          sources,
          facts,
          checklist: [],
          guidance: hit.match === 'partial' ? '按相似度匹配到内置条目，请确认标语原文是否一致。' : '可直接出片。',
          next: '调用 red_slogan_deck，slogan 传台词原文即可；如需改写叙事，再传 acts/insight。',
        }
      }
      return {
        ok: true,
        matched: false,
        slogan,
        canonical: slogan,
        era: '', place: '', carrier: '', caution: '',
        sourceCount: 0,
        sources: [],
        facts: [],
        checklist: [
          '用“标语原文＋地点＋年份”做两路独立检索，取交集；分歧处标注，不擅自取舍。',
          '优先来源：人民网、中国共产党新闻网、中央党史和文献研究院、学习时报、中国军网、省级以上博物馆或纪念馆官网、地方党报。',
          '每条来源必须能填出：名称、编著者/提供方、出版信息或权威链接、引用定位（页码/段落/篇目）、引文原文。',
          '核实载体：这句话是刷在墙上、写在信里、题在纸上，还是口号？不确定就写“待核”，不要默认成墙标。',
          '至少凑齐 3 条来源，其中 1 条为权威党史文献或纪念馆释文。',
          '不要使用百科、自媒体、短视频文案作为唯一来源；找不到权威来源就不做这条标语。',
        ],
        guidance: '把查到的来源按 {name, author, info, url, locator, quote} 传给 red_slogan_deck；如能写出分幕叙事，同时传 acts（每幕 title/body/facts/quote），PPT 会更好看。',
        next: '联网查证后调用 red_slogan_deck。',
      }
    },
  }

  const deckTool = {
    name: 'red_slogan_deck',
    description: '把一句红色标语生成 16:9 故事链 PPT：从标语诞生、传播、守护到精神传承，自动附史实对照页、史料出处页与演讲备注。'
      + '内置井冈山、古田、延安、渡江等经典标语的权威史料，一句话即可出片；库外标语必须先在 sources 里提交至少 3 条已核验来源（名称/编著者/出版信息或链接/引用定位/引文），否则返回 NEEDS_EVIDENCE 而不出片。'
      + '用户要求“红色标语故事 PPT”“标语故事链”“一句话出 PPT”时使用本工具。',
    parameters: {
      slogan: { type: 'string', required: true, description: '标语原文，例如“打土豪，分田地”。' },
      sources: {
        type: 'array',
        description: '库外标语的已核验来源；每条需 name、author、info 或 url、locator、quote。内置条目可省略。',
        items: {
          type: 'object', additionalProperties: false,
          properties: {
            name: { type: 'string', required: true },
            author: { type: 'string' },
            info: { type: 'string' },
            url: { type: 'string' },
            locator: { type: 'string' },
            quote: { type: 'string' },
          },
        },
      },
      acts: {
        type: 'array',
        description: '可选：自定义分幕叙事，覆盖内置叙事。每幕含 title、body（字符串或字符串数组）、facts（[标签,值] 数组）、quote、quoteSource、sourceIds。',
        items: {
          type: 'object', additionalProperties: true,
          properties: {
            no: { type: 'string' },
            title: { type: 'string', required: true },
            kicker: { type: 'string' },
            summary: { type: 'string' },
            body: { type: 'array', items: { type: 'string' } },
            facts: { type: 'array', items: { type: 'array', items: { type: 'string' } } },
            quote: { type: 'string' },
            quoteSource: { type: 'string' },
            sourceIds: { type: 'array', items: { type: 'number' } },
            note: { type: 'string' },
          },
        },
      },
      insight: {
        type: 'object', additionalProperties: true,
        description: '可选：精神内核，{title, lead, points:[{word,text}], tail}。',
      },
      inheritance: {
        type: 'object', additionalProperties: true,
        description: '可选：传承页，{title, body, highlight, timeline:[{year,label}]}。',
      },
      outDir: { type: 'string', description: '可选：输出目录；默认 Session 工作目录下的“红色标语故事”。' },
      fileName: { type: 'string', description: '可选：文件名（不含扩展名）。' },
    },
    output: {
      schema: {
        type: 'object', additionalProperties: false,
        required: ['ok', 'code', 'message', 'slogan', 'matched', 'pptxPath', 'storyPath', 'markdownPath', 'slides', 'sourceCount', 'actCount', 'warnings', 'checklist', 'python'],
        properties: {
          ok: { type: 'boolean' },
          code: { type: 'string' },
          message: { type: 'string' },
          slogan: { type: 'string' },
          matched: { type: 'boolean' },
          pptxPath: { type: 'string' },
          storyPath: { type: 'string' },
          markdownPath: { type: 'string' },
          slides: { type: 'integer' },
          sourceCount: { type: 'integer' },
          actCount: { type: 'integer' },
          warnings: { type: 'array', items: { type: 'string' } },
          checklist: { type: 'array', items: { type: 'string' } },
          python: { type: 'string' },
        },
      },
      render: (_args, value) => {
        if (!value.ok) {
          const lines = [`【未出片】${value.message}`]
          for (const item of value.checklist) lines.push(`  - ${item}`)
          return textRender(lines)
        }
        const lines = [
          `已生成：${value.pptxPath}`,
          `共 ${value.slides} 页 · ${value.actCount} 幕 · 史料 ${value.sourceCount} 条`,
          `故事 JSON：${value.storyPath}`,
          `讲稿与史料表：${value.markdownPath}`,
        ]
        if (value.warnings.length) {
          lines.push('注意：')
          for (const warning of value.warnings) lines.push(`  - ${warning}`)
        }
        return textRender(lines)
      },
    },
    async execute(args, exec) {
      const slogan = String(args.slogan ?? '').trim()
      if (!slogan) throw new Error('slogan 不能为空')
      const hit = findEntry(slogan)
      const overrideSources = cleanSources(args.sources)
      const entrySources = hit ? cleanSources(hit.entry.sources) : []
      const sources = overrideSources.length > 0 ? overrideSources : entrySources

      if (sources.length < 3) {
        return {
          ok: false, code: 'NEEDS_EVIDENCE',
          message: `“${slogan}”不在内置史料库，且只拿到 ${sources.length} 条来源；至少需要 3 条已核验来源才能出片。`,
          slogan, matched: Boolean(hit),
          pptxPath: '', storyPath: '', markdownPath: '',
          slides: 0, sourceCount: sources.length, actCount: 0,
          warnings: [], checklist: [
            '先调用 red_slogan_lookup 获取检索清单。',
            '用 web_search / web_fetch 检索权威来源（人民网、中国共产党新闻网、中央党史和文献研究院、学习时报、中国军网、纪念馆官网、地方党报）。',
            '每条来源补齐：名称、编著者/提供方、出版信息或权威链接、引用定位、引文原文。',
            '把 sources 传给 red_slogan_deck 重试；如能分幕叙事，同时传 acts。',
          ],
          python: '',
        }
      }

      const problems = sourceProblems(sources)
      if (problems.length > 0) {
        return {
          ok: false, code: 'INCOMPLETE_SOURCES',
          message: `史料信息不完整，暂不生成 PPT：${problems.slice(0, 4).join('；')}`,
          slogan, matched: Boolean(hit),
          pptxPath: '', storyPath: '', markdownPath: '',
          slides: 0, sourceCount: sources.length, actCount: 0,
          warnings: problems, checklist: ['补齐每条来源的名称、编著者/提供方、出版信息或链接、引用定位、引文原文后重试。'],
          python: '',
        }
      }

      const overrides = pickStoryFields(args)
      overrides.sources = sources
      let story = hit ? mergeStory(hit.entry, overrides) : genericStory(slogan, sources, overrides)
      story = withRealNewlines(sanitizeStory(story))

      if (!story.acts || story.acts.length === 0) {
        return {
          ok: false, code: 'NO_NARRATIVE',
          message: '没有可用的分幕叙事：内置库未命中时，请传 acts（每幕含 title 与 body）。',
          slogan, matched: Boolean(hit),
          pptxPath: '', storyPath: '', markdownPath: '',
          slides: 0, sourceCount: sources.length, actCount: 0,
          warnings: [], checklist: ['用已核实的史料写出 3—5 幕，每幕 title + body，并给 sourceIds。'],
          python: '',
        }
      }

      const warnings = []
      if (!hit) warnings.push('库外标语：叙事由调用方撰写，插件只保证出处字段完整。')
      for (const act of story.acts) {
        if (act.body.length === 0) warnings.push(`第 ${act.no} 幕没有正文。`)
      }

      let cwd = process.cwd()
      try {
        if (exec.agent !== undefined) cwd = await ctx.workingDirectory.ensure(exec.agent, exec.signal)
      } catch (error) {
        warnings.push('未能解析 Session 工作目录，已使用进程当前目录。')
      }
      const outDir = resolve(cwd, String(args.outDir ?? '').trim() || '红色标语故事')
      mkdirSync(outDir, { recursive: true })

      const actual = getPython()
      if (!actual.python) {
        return {
          ok: false, code: 'PYTHON_UNAVAILABLE',
          message: '找不到可用的 python-pptx 运行时，无法渲染 PPT。可在插件 config 里设置 pythonPath。',
          slogan, matched: Boolean(hit),
          pptxPath: '', storyPath: '', markdownPath: '',
          slides: 0, sourceCount: sources.length, actCount: story.acts.length,
          warnings: actual.tried.map(item => `${item.path}: ${item.error ?? item.version}`),
          checklist: ['在 cordis.patch.yml 的插件 config 中设置 pythonPath 指向带 python-pptx 的解释器。'],
          python: '',
        }
      }

      const base = String(args.fileName ?? '').trim() || `红色标语故事_${slugify(slogan)}_${stamp()}`
      const pptxPath = join(outDir, `${base}.pptx`)
      const storyPath = join(outDir, `${base}.story.json`)
      const markdownPath = join(outDir, `${base}.讲稿.md`)
      writeFileSync(storyPath, JSON.stringify(story, null, 2), 'utf8')
      writeFileSync(markdownPath, buildMarkdown(story, { matched: Boolean(hit), entryId: hit?.entry.id ?? '' }), 'utf8')

      let slides = 0
      try {
        const result = await run(actual.python, [RENDERER_PATH, storyPath, pptxPath], { cwd, signal: exec.signal })
        const parsed = JSON.parse(String(result.stdout).trim().split('\n').pop())
        slides = Number(parsed.slides ?? 0)
      } catch (error) {
        return {
          ok: false, code: 'RENDER_FAILED',
          message: `PPT 渲染失败：${String(error.message ?? error).slice(0, 500)}`,
          slogan, matched: Boolean(hit),
          pptxPath: '', storyPath, markdownPath,
          slides: 0, sourceCount: sources.length, actCount: story.acts.length,
          warnings, checklist: ['故事 JSON 与讲稿已保留，可修复后重跑。'],
          python: actual.python,
        }
      }

      return {
        ok: true, code: 'OK',
        message: `已生成 ${slides} 页故事链 PPT。`,
        slogan, matched: Boolean(hit),
        pptxPath, storyPath, markdownPath, slides,
        sourceCount: sources.length, actCount: story.acts.length,
        warnings, checklist: [],
        python: actual.python,
      }
    },
  }

  ctx.tools.register(lookupTool)
  ctx.tools.register(deckTool)
  ctx.skills.register({
    name: 'red-slogan-story',
    description: '把一句红色标语做成讲述“从诞生到精神传承”的故事链 PPT：先查证史实与出处，再出 16:9 演示文稿。用户提到红色标语、口号、标语故事、党史宣讲 PPT 时使用。',
    whenToUse: '用户想把一句红色标语/口号变成故事链 PPT、微视频文案或党史宣讲材料时。',
    content: loadSkillBody(),
    resourceBase: { kind: 'directory', path: PKG_DIR },
  })
}
