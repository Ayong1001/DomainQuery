const fs = require('fs')
const path = require('path')
const xlsx = require('xlsx')
const readline = require('readline')

const ENABLE_CACHE = true // 缓存开关，默认true打开
const ALIYUN_TIMEOUT_MS = 8000 // 阿里云请求超时（毫秒）
const BASE_DIR =
  typeof process !== 'undefined' && process.pkg
    ? path.dirname(process.execPath)
    : process.cwd() // 工作目录：打包=可执行文件目录；开发=当前工作目录
const CACHE_FILE = path.join(BASE_DIR, 'domain_query_cache.json') // 缓存文件路径
const APPCODE_FILE = path.join(BASE_DIR, 'appcode.txt') // appcode文件路径

/**
 * 确保结果输出目录 result 存在，若不存在则创建
 * @returns {string} 结果目录的绝对路径
 */
function ensureResultDir() {
  const dir = path.join(BASE_DIR, 'result')
  if (!fs.existsSync(dir)) {
    fs.mkdirSync(dir, { recursive: true })
  }
  return dir
}

/**
 * 从文件读取appcode
 * @returns {string|null} appcode字符串，如果文件不存在或读取失败则返回null
 */
function loadAppcode() {
  try {
    if (fs.existsSync(APPCODE_FILE)) {
      const appcode = fs.readFileSync(APPCODE_FILE, 'utf8').trim()
      return appcode || null
    }
  } catch (e) {
    console.log(`读取appcode失败: ${e && e.message ? e.message : e}`)
  }
  return null
}

/**
 * 保存appcode到文件
 * @param {string} appcode appcode字符串
 */
function saveAppcode(appcode) {
  try {
    fs.writeFileSync(APPCODE_FILE, appcode.trim(), 'utf8')
    console.log(`appcode已保存到: ${APPCODE_FILE}`)
  } catch (e) {
    console.log(`保存appcode失败: ${e && e.message ? e.message : e}`)
  }
}

/**
 * 提示用户输入新的appcode
 * @returns {Promise<string>} 用户输入的appcode
 */
function promptForAppcode() {
  return new Promise((resolve) => {
    const rl = readline.createInterface({
      input: process.stdin,
      output: process.stdout
    })
    
    console.log('\n⚠️  连续查询失败次数过多')
    console.log('请访问 https://market.aliyun.com/detail/cmapi00065249?spm=5176.29867242_2049197012.0.0.946d3e7ej1P9wF#sku=yuncode5924900001 获取新的appcode')
    console.log('')
    
    rl.question('请输入新的appcode: ', (answer) => {
      rl.close()
      resolve(answer.trim())
    })
  })
}

/**
 * 读取本地缓存文件，将域名到公司名的映射加载为对象
 * @returns {Record<string,string>} 缓存映射对象
 */
function loadCache() {
  if (!ENABLE_CACHE) return {}
  try {
    if (fs.existsSync(CACHE_FILE)) {
      const text = fs.readFileSync(CACHE_FILE, 'utf8')
      const obj = JSON.parse(text)
      return obj && typeof obj === 'object' ? obj : {}
    }
  } catch (e) {
    console.log(`读取缓存失败，将忽略: ${e && e.message ? e.message : e}`)
  }
  return {}
}

/**
 * 将内存中的缓存映射写回到本地缓存文件
 * @param {Record<string,string>} cacheObj 缓存映射对象
 */
function saveCache(cacheObj) {
  if (!ENABLE_CACHE) return
  try {
    fs.writeFileSync(CACHE_FILE, JSON.stringify(cacheObj, null, 2), 'utf8')
    console.log(`缓存已保存: ${CACHE_FILE}`)
  } catch (e) {
    console.log(`写入缓存失败: ${e && e.message ? e.message : e}`)
  }
}

/**
 * 将数字格式化为两位字符串（前导零）
 * @param {number} n 数字
 * @returns {string} 两位字符串
 */
function formatTwoDigits(n) {
  return n.toString().padStart(2, '0')
}

/**
 * 生成输出 Excel 文件名，格式：时-分-秒-月-日-年.xlsx
 * @param {Date} [date=new Date()] 时间对象
 * @returns {string} 文件名
 */
function buildOutputFileName(date = new Date()) {
  const hh = formatTwoDigits(date.getHours())
  const mm = formatTwoDigits(date.getMinutes())
  const ss = formatTwoDigits(date.getSeconds())
  const M = formatTwoDigits(date.getMonth() + 1)
  const d = formatTwoDigits(date.getDate())
  const yyyy = date.getFullYear()
  return `${hh}-${mm}-${ss}-${M}-${d}-${yyyy}.xlsx`
}

/**
 * 格式化时间为 yyyy-MM-dd HH:mm:ss
 * @param {Date} d 时间对象
 * @returns {string} 格式化字符串
 */
function formatDateTime(d) {
  const y = d.getFullYear()
  const M = formatTwoDigits(d.getMonth() + 1)
  const D = formatTwoDigits(d.getDate())
  const h = formatTwoDigits(d.getHours())
  const m = formatTwoDigits(d.getMinutes())
  const s = formatTwoDigits(d.getSeconds())
  return `${y}-${M}-${D} ${h}:${m}:${s}`
}

/**
 * 规范化域名：去协议/路径、去前缀 www.
 * @param {string} input 原始输入（可能是 URL 或域名）
 * @returns {string} 规范化后的域名（小写），无则返回空串
 */
function normalizeDomain(input) {
  if (!input) return ''
  let value = String(input).trim()
  // Remove surrounding quotes/spaces
  value = value.replace(/^\s+|\s+$/g, '')
  // If it looks like a URL with scheme or path, use URL to parse
  try {
    const hasScheme = /^[a-zA-Z]+:/.test(value)
    const url = new URL(hasScheme ? value : `http://${value}`)
    let host = url.hostname.toLowerCase()
    if (host.startsWith('www.')) host = host.slice(4)
    return host
  } catch (e) {
    // Fallback: take until first slash or space, strip leading www.
    let host = value.split(/[\s/]/)[0].toLowerCase()
    if (host.startsWith('www.')) host = host.slice(4)
    return host
  }
}

/**
 * 通过阿里云 icpv4 接口查询域名备案主体公司名
 * 请求：POST https://icpv4.market.alicloudapi.com/api/query_icp_v4
 * Body: { keyword: domain }
 * Header: Authorization: APPCODE <AppCode>
 * @param {string} domain 域名（不含协议/路径）
 * @param {string} appcode appcode字符串
 * @returns {Promise<{companyName:string|null,provider:string,error:string|null,statusCode:number|null}>}
 */
async function queryIcpViaAliyun(domain, appcode) {
  try {
    const controller = new AbortController()
    const t = setTimeout(() => controller.abort(), ALIYUN_TIMEOUT_MS)
    const resp = await fetch(
      'https://icpv4.market.alicloudapi.com/api/query_icp_v4',
      {
        method: 'POST',
        headers: {
          Authorization: `APPCODE ${appcode}`,
          'Content-Type': 'application/json; charset=UTF-8',
        },
        body: JSON.stringify({ keyword: domain }),
        signal: controller.signal,
      },
    )
    clearTimeout(t)
    
    // 检查响应状态码
    if (resp.status === 403) {
      return {
        companyName: null,
        record: null,
        provider: 'aliyun',
        error: 'appcode使用次数不足',
        statusCode: 403,
      }
    }
    
    let data = null
    try {
      data = await resp.json()
    } catch (_) {
      data = null
    }
    // 规范化记录，优先按 { code:200, data:[...] } 结构解析
    let record = null
    if (data && Number(data.code) === 200) {
      if (Array.isArray(data.data) && data.data.length > 0) {
        record = data.data[0] || null
      } else if (data.data && typeof data.data === 'object') {
        record = data.data
      }
    }
    // 其他兼容结构兜底：将不同字段名映射到标准字段
    if (!record && data) {
      const candidate = data.data || data.result || data.icpInfo || null
      if (candidate && typeof candidate === 'object') record = candidate
    }
    const companyName = record && (record.unit || record.companyName || record.subject || record.mainLicenseSubject) || null
    return {
      companyName: companyName || null,
      record: record || null,
      provider: 'aliyun',
      error: companyName ? null : '未从响应中解析到公司名',
      statusCode: resp.status,
    }
  } catch (err) {
    return {
      companyName: null,
      record: null,
      provider: 'aliyun',
      error: err && err.message ? err.message : '请求失败',
      statusCode: null,
    }
  }
}

/**
 * 统一的查询入口（当前仅阿里云），返回详细对象
 * @param {string} domain 域名
 * @param {string} appcode appcode字符串
 * @returns {Promise<{companyName:string, provider:string, error:string|null, statusCode:number|null}>}
 */
async function queryCompanyNameDetailed(domain, appcode) {
  const ali = await queryIcpViaAliyun(domain, appcode)
  if (ali.companyName) return ali
  return {
    companyName: '查询失败',
    record: null,
    provider: 'aliyun',
    error: ali.error || 'aliyun failed',
    statusCode: ali.statusCode,
  }
}

/**
 * 从 Excel 首张表读取域名：
 * - 优先寻找标题为“上报域名”的列；找不到则使用第一列
 * - 单元格内若包含回车，按多行拆分
 * @param {string} filePath Excel 文件路径
 * @returns {string[]} 读取到的域名列表（已规范化，可能包含重复）
 */
function readDomainsFromExcel(filePath) {
  const wb = xlsx.readFile(filePath)
  const sheetName = wb.SheetNames[0]
  const sheet = wb.Sheets[sheetName]
  const rows = xlsx.utils.sheet_to_json(sheet, { header: 1, defval: '' })
  if (rows.length === 0) return []
  const header = rows[0].map(v => String(v).trim())
  let domainColIdx = 0
  const idx = header.findIndex(h => h === '上报域名')
  if (idx >= 0) domainColIdx = idx
  const domains = []
  for (let i = 1; i < rows.length; i++) {
    const raw = rows[i][domainColIdx]
    if (typeof raw === 'string' && raw.includes('\n')) {
      const parts = raw
        .split(/\r?\n+/)
        .map(s => s.trim())
        .filter(Boolean)
      for (const p of parts) {
        const normalized = normalizeDomain(p)
        if (normalized) domains.push(normalized)
      }
    } else {
      const normalized = normalizeDomain(raw)
      if (normalized) domains.push(normalized)
    }
  }
  return domains
}

/**
 * 执行域名查询的核心逻辑
 * @param {string[]} uniqueDomains 去重后的域名列表
 * @param {string} appcode appcode字符串
 * @returns {Promise<{domainToRecord: Map, cache: Object, shouldRestart: boolean}>}
 */
async function executeDomainQuery(uniqueDomains, appcode) {
  const domainToRecord = new Map()
  const cache = loadCache()
  let consecutiveErrors = 0
  const MAX_CONSECUTIVE_ERRORS = 10
  
  for (const d of uniqueDomains) {
    // 缓存兼容两种形态：旧版 string，新版 { record, firstQueryAt }
    if (ENABLE_CACHE && cache && cache[d]) {
      if (typeof cache[d] === 'string') {
        domainToRecord.set(d, {
          record: { unit: cache[d] },
          firstQueryAt: formatDateTime(new Date()),
        })
        console.log(`缓存命中(旧格式): ${d} => ${cache[d]}`)
        continue
      } else if (typeof cache[d] === 'object') {
        const entry = cache[d]
        domainToRecord.set(d, {
          record: entry.record || null,
          firstQueryAt: entry.firstQueryAt || formatDateTime(new Date()),
        })
        const name = entry && entry.record ? (entry.record.unit || entry.record.companyName || '') : ''
        console.log(`缓存命中: ${d} => ${name}`)
        continue
      }
    }
    
    console.log(`查询开始: ${d} (aliyun)`)
    try {
      const detail = await queryCompanyNameDetailed(d, appcode)
      
      const name = detail.companyName || '未找到'
      const nowStr = formatDateTime(new Date())
      
      // 检查查询是否成功，只有真正成功时才保存结果
      if (name && name !== '未找到' && name !== '查询失败') {
        domainToRecord.set(d, { record: detail.record, firstQueryAt: nowStr })
        consecutiveErrors = 0
        console.log(`查询成功: ${d} => ${name} [${detail.provider}]`)
        
        if (ENABLE_CACHE) {
          cache[d] = { record: detail.record, firstQueryAt: nowStr }
        }
      } else {
        consecutiveErrors++
        console.log(`查询失败: ${d} => ${name} [连续错误: ${consecutiveErrors}/${MAX_CONSECUTIVE_ERRORS}]`)
        
        // 检查是否达到最大连续错误数
        if (consecutiveErrors >= MAX_CONSECUTIVE_ERRORS) {
          console.log(`\n⚠️  连续错误次数已达到 ${MAX_CONSECUTIVE_ERRORS} 次，查询终止`)
          return { domainToRecord, cache, shouldRestart: true }
        }
      }
      
      // 简单节流，避免触发限流
      await new Promise(r => setTimeout(r, 200))
    } catch (e) {
      consecutiveErrors++
      console.log(
        `查询异常: ${d} => 查询失败 (${
          e && e.message ? e.message : 'unknown'
        }) [连续错误: ${consecutiveErrors}/${MAX_CONSECUTIVE_ERRORS}]`,
      )
      
      // 检查是否达到最大连续错误数
      if (consecutiveErrors >= MAX_CONSECUTIVE_ERRORS) {
        console.log(`\n⚠️  连续错误次数已达到 ${MAX_CONSECUTIVE_ERRORS} 次，查询终止`)
        return { domainToRecord, cache, shouldRestart: false }
      }
    }
  }
  
  return { domainToRecord, cache, shouldRestart: false }
}

/**
 * 主流程：读取域名 -> 去重 -> 查询（带缓存）-> 生成结果 Excel
 */
async function main() {
  const inputPath = path.join(BASE_DIR, 'domain.xlsx')
  if (!fs.existsSync(inputPath)) {
    console.error('未找到输入文件: domain.xlsx')
    process.exit(1)
  }
  
  console.log('开始读取 Excel: domain.xlsx')
  console.log(`当前运行目录: ${BASE_DIR}`)
  if (ENABLE_CACHE) console.log(`缓存文件路径: ${CACHE_FILE}`)
  
  // 加载appcode
  let appcode = loadAppcode()
  if (!appcode) {
    console.log('未找到appcode文件，请手动输入appcode')
    appcode = await promptForAppcode()
    if (!appcode) {
      console.error('未输入appcode，程序退出')
      process.exit(1)
    }
    saveAppcode(appcode)
  } else {
    console.log('已加载appcode')
  }
  
  const domains = readDomainsFromExcel(inputPath)
  if (domains.length === 0) {
    console.error('未在 Excel 中找到任何域名。请确认第一列标题为 "上报域名"。')
    process.exit(1)
  }

  // Quick provider availability probe (skip free providers if unreachable)
  console.log('将仅使用阿里云 icpv4.market.alicloudapi.com 进行查询')

  // De-duplicate while preserving order
  const seen = new Set()
  const uniqueDomains = domains.filter(d => {
    if (seen.has(d)) return false
    seen.add(d)
    return true
  })
  console.log(
    `待查询域名数: 原始 ${domains.length}，去重后 ${uniqueDomains.length}`,
  )

  let domainToRecord, cache, shouldRestart
  
  // 主查询循环，支持appcode更新后重新开始
  while (true) {
    const result = await executeDomainQuery(uniqueDomains, appcode)
    domainToRecord = result.domainToRecord
    cache = result.cache
    shouldRestart = result.shouldRestart
    
    if (!shouldRestart) {
      break // 正常完成或连续错误终止
    }
    
    // 需要重新开始（连续错误达到阈值）- 先生成当前结果文件
    console.log('\n正在生成当前查询结果...')
    
    // 生成当前结果文件
    const aoa = [[
      '序号',
      '上报域名',
      '主办单位名称',
      '主办单位性质',
      '服务备案号',
      '审核日期',
      '主体备案号',
      '站点名称',
      '首页地址',
      '负责人',
      '限制访问',
      '内容类型名称',
      '查询时间',
    ]]
    // 只保存成功查询的域名结果
    let index = 1
    for (const [d, entry] of domainToRecord) {
      const r = entry.record || {}
      aoa.push([
        index++,
        d || '',
        r.unit || r.companyName || r.subject || r.mainLicenseSubject || '',
        r.kind || '',
        r.icp || '',
        r.pass_time || '',
        r.main_icp || '',
        r.site_name || '',
        r.home_url || '',
        r.leader_name || '',
        r.limit_access || '',
        r.content_type_name || '',
        entry.firstQueryAt || '',
      ])
    }

    const outWb = xlsx.utils.book_new()
    const outSheet = xlsx.utils.aoa_to_sheet(aoa)
    xlsx.utils.book_append_sheet(outWb, outSheet, '结果')

    const outDir = ensureResultDir()
    const outName = buildOutputFileName()
    const outPath = path.join(outDir, outName)
    xlsx.writeFile(outWb, outPath)
    console.log(`已输出文件: ${outPath}`)
    if (ENABLE_CACHE) saveCache(cache)
    
    console.log('\n需要更新appcode，请重新输入')
    const newAppcode = await promptForAppcode()
    if (newAppcode) {
      appcode = newAppcode
      saveAppcode(appcode)
      console.log('appcode已更新，重新开始查询...')
      // 清空当前查询结果，重新开始
      domainToRecord.clear()
    } else {
      console.log('未输入新的appcode，程序结束')
      return
    }
  }

  // 正常完成查询，生成最终结果文件
  console.log('\n查询完成，正在生成结果文件...')
  const aoa = [[
    '序号',
    '上报域名',
    '主办单位名称',
    '主办单位性质',
    '服务备案号',
    '审核日期',
    '主体备案号',
    '站点名称',
    '首页地址',
    '负责人',
    '限制访问',
    '内容类型名称',
    '查询时间',
  ]]
  // 只保存成功查询的域名结果
  let index = 1
  for (const [d, entry] of domainToRecord) {
    const r = entry.record || {}
    aoa.push([
      index++,
      d || '',
      r.unit || r.companyName || r.subject || r.mainLicenseSubject || '',
      r.kind || '',
      r.icp || '',
      r.pass_time || '',
      r.main_icp || '',
      r.site_name || '',
      r.home_url || '',
      r.leader_name || '',
      r.limit_access || '',
      r.content_type_name || '',
      entry.firstQueryAt || '',
    ])
  }

  const outWb = xlsx.utils.book_new()
  const outSheet = xlsx.utils.aoa_to_sheet(aoa)
  xlsx.utils.book_append_sheet(outWb, outSheet, '结果')

  const outDir = ensureResultDir()
  const outName = buildOutputFileName()
  const outPath = path.join(outDir, outName)
  xlsx.writeFile(outWb, outPath)
  console.log(`已输出文件: ${outPath}`)
  if (ENABLE_CACHE) saveCache(cache)
}

main().catch(err => {
  console.error('执行失败:', err)
  process.exit(1)
})
