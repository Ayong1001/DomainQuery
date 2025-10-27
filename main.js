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
  return new Promise(resolve => {
    const rl = readline.createInterface({
      input: process.stdin,
      output: process.stdout,
    })

    console.log('\n⚠️  请访问以下地址获取新的appcode')
    console.log(
      'https://market.aliyun.com/detail/cmapi00065249?spm=5176.29867242_2049197012.0.0.946d3e7ej1P9wF#sku=yuncode5924900001',
    )
    console.log('')

    rl.question('请输入新的appcode: ', answer => {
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
  return `${hh}-${mm}-${ss}-${M}-${d}-${yyyy}-domain.xlsx`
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
    const companyName =
      (record &&
        (record.unit ||
          record.companyName ||
          record.subject ||
          record.mainLicenseSubject)) ||
      null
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

// 旧的 readDomainsFromExcel 已不再使用，逻辑由 readExcelPlan 覆盖

/**
 * 读取 Excel 并根据“查询时间”筛选需要查询的域名，同时保留原始行用于最终回填导出
 * 仅当该行“查询时间”为空时，才纳入查询范围
 * @param {string} filePath Excel 文件路径
 * @returns {{
 *   sheetName: string,
 *   rows: any[][],               // 原始表的二维数组（包含表头）
 *   header: string[],            // 规范化后的表头
 *   domainColIdx: number,        // 上报域名列索引（或0）
 *   timeColIdx: number,          // 查询时间列索引（-1表示不存在）
 *   rowIndexByDomain: Map<string, number[]>, // 待查询域名到其所在的行索引列表（仅包含查询时间为空的行）
 *   domainsToQuery: string[],    // 需要查询的域名列表（可含重复，后续再去重）
 * }}
 */
function readExcelPlan(filePath) {
  const wb = xlsx.readFile(filePath)
  const sheetName = wb.SheetNames[0]
  const sheet = wb.Sheets[sheetName]
  const rows = xlsx.utils.sheet_to_json(sheet, { header: 1, defval: '' })
  if (rows.length === 0) {
    return {
      sheetName,
      rows,
      header: [],
      domainColIdx: 0,
      timeColIdx: -1,
      rowIndexByDomain: new Map(),
      domainsToQuery: [],
    }
  }
  const header = rows[0].map(v => String(v).trim())
  let domainColIdx = 0
  const idx = header.findIndex(h => h === '上报域名')
  if (idx >= 0) domainColIdx = idx
  const timeColIdx = header.findIndex(h => h === '查询时间')

  const rowIndexByDomain = new Map()
  const domainsToQuery = []

  for (let i = 1; i < rows.length; i++) {
    const raw = rows[i][domainColIdx]
    const timeVal = timeColIdx >= 0 ? rows[i][timeColIdx] : ''
    const shouldProcess = !timeVal // 仅当查询时间为空
    if (!shouldProcess) continue

    if (typeof raw === 'string' && raw.includes('\n')) {
      const parts = raw
        .split(/\r?\n+/)
        .map(s => s.trim())
        .filter(Boolean)
      for (const p of parts) {
        const normalized = normalizeDomain(p)
        if (!normalized) continue
        domainsToQuery.push(normalized)
        if (!rowIndexByDomain.has(normalized))
          rowIndexByDomain.set(normalized, [])
        rowIndexByDomain.get(normalized).push(i)
      }
    } else {
      const normalized = normalizeDomain(raw)
      if (!normalized) continue
      domainsToQuery.push(normalized)
      if (!rowIndexByDomain.has(normalized))
        rowIndexByDomain.set(normalized, [])
      rowIndexByDomain.get(normalized).push(i)
    }
  }

  return {
    sheetName,
    rows,
    header,
    domainColIdx,
    timeColIdx,
    rowIndexByDomain,
    domainsToQuery,
  }
}

/**
 * 基于查询结果将数据回填到原始行，生成最终导出的二维数组
 * - 若表头缺少目标字段，会自动追加该列
 * - 仅回填原先“查询时间”为空的行（避免改动既有数据）
 * @param {ReturnType<typeof readExcelPlan>} plan
 * @param {Map<string, {record:any, firstQueryAt:string}>} domainToRecord
 * @returns {any[][]} 导出用二维数组（包含表头）
 */
function buildAugmentedOutput(plan, domainToRecord) {
  const rows = plan.rows.map(r => (Array.isArray(r) ? r.slice() : []))
  const header = rows[0] ? rows[0].map(v => String(v).trim()) : []

  // 确保表头包含这些字段
  const ensureCol = name => {
    let idx = header.findIndex(h => h === name)
    if (idx === -1) {
      header.push(name)
      idx = header.length - 1
      // 将所有行扩至新长度
      for (let i = 0; i < rows.length; i++) {
        while (rows[i].length < header.length) rows[i].push('')
      }
    }
    return idx
  }

  const colIdx = {
    name: ensureCol('主办单位名称'),
    kind: ensureCol('主办单位性质'),
    icp: ensureCol('服务备案号'),
    pass_time: ensureCol('审核日期'),
    main_icp: ensureCol('主体备案号'),
    site_name: ensureCol('站点名称'),
    home_url: ensureCol('首页地址'),
    leader_name: ensureCol('负责人'),
    limit_access: ensureCol('限制访问'),
    content_type_name: ensureCol('内容类型名称'),
    query_time: ensureCol('查询时间'),
  }

  // 回填：仅处理原先查询时间为空的那些行（plan.rowIndexByDomain 中保存的是那些行）
  for (const [domain, entry] of domainToRecord) {
    const rowsToFill = plan.rowIndexByDomain.get(domain)
    if (!rowsToFill || rowsToFill.length === 0) continue
    const r = entry && entry.record ? entry.record : {}
    const name =
      r.unit || r.companyName || r.subject || r.mainLicenseSubject || ''
    const nowStr = entry.firstQueryAt || ''
    for (const i of rowsToFill) {
      // 行长度同步到表头
      while (rows[i].length < header.length) rows[i].push('')
      rows[i][colIdx.name] = name || ''
      rows[i][colIdx.kind] = r.kind || ''
      rows[i][colIdx.icp] = r.icp || ''
      rows[i][colIdx.pass_time] = r.pass_time || ''
      rows[i][colIdx.main_icp] = r.main_icp || ''
      rows[i][colIdx.site_name] = r.site_name || ''
      rows[i][colIdx.home_url] = r.home_url || ''
      rows[i][colIdx.leader_name] = r.leader_name || ''
      rows[i][colIdx.limit_access] = r.limit_access || ''
      rows[i][colIdx.content_type_name] = r.content_type_name || ''
      rows[i][colIdx.query_time] = nowStr
    }
  }

  // 写回规范化表头
  rows[0] = header
  return rows
}

/**
 * 统一导出函数：将二维数组写入 Excel 文件
 * @param {any[][]} outRows
 * @param {string} sheetName
 * @returns {string} 输出文件绝对路径
 */
function writeOutputRows(outRows, sheetName) {
  const outWb = xlsx.utils.book_new()
  const outSheet = xlsx.utils.aoa_to_sheet(outRows)
  xlsx.utils.book_append_sheet(outWb, outSheet, sheetName || '结果')
  const outDir = ensureResultDir()
  const outName = buildOutputFileName()
  const outPath = path.join(outDir, outName)
  xlsx.writeFile(outWb, outPath)
  console.log(`已输出文件: ${outPath}`)
  return outPath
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
        const name =
          entry && entry.record
            ? entry.record.unit || entry.record.companyName || ''
            : ''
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
        console.log(
          `查询失败: ${d} => ${name} [连续错误: ${consecutiveErrors}/${MAX_CONSECUTIVE_ERRORS}]`,
        )

        // 检查是否达到最大连续错误数
        if (consecutiveErrors >= MAX_CONSECUTIVE_ERRORS) {
          console.log(
            `\n⚠️  连续错误次数已达到 ${MAX_CONSECUTIVE_ERRORS} 次，查询终止`,
          )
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
        console.log(
          `\n⚠️  连续错误次数已达到 ${MAX_CONSECUTIVE_ERRORS} 次，查询终止`,
        )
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

  const plan = readExcelPlan(inputPath)
  if (!plan.rows || plan.rows.length === 0) {
    console.error('Excel 为空或未读取到任何数据。')
    process.exit(1)
  }
  const domains = plan.domainsToQuery
  if (domains.length === 0) {
    console.log(
      '未发现需要查询的行（所有行均已有“查询时间”或无可用域名），将直接导出原始表内容。',
    )
    const outRows = buildAugmentedOutput(plan, new Map())
    writeOutputRows(outRows, plan.sheetName)
    return
  }

  // Quick provider availability probe (skip free providers if unreachable)
  console.log('使用阿里云 icpv4.market.alicloudapi.com 进行查询')

  // De-duplicate while preserving order
  const seen = new Set()
  const uniqueDomains = domains.filter(d => {
    if (seen.has(d)) return false
    seen.add(d)
    return true
  })
  const originalTotal = Math.max(0, (plan.rows && plan.rows.length ? plan.rows.length - 1 : 0))
  console.log(
    `待查询域名数: 原始总数据 ${originalTotal}，去掉有"查询时间"并去重后 ${uniqueDomains.length}`,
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

    // 生成当前结果文件（保留原有行数和顺序，仅回填新增查询的数据）
    const outRows = buildAugmentedOutput(plan, domainToRecord)
    const outPath = writeOutputRows(outRows, plan.sheetName)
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
  const outRows = buildAugmentedOutput(plan, domainToRecord)
  const outPath = writeOutputRows(outRows, plan.sheetName)
  if (ENABLE_CACHE) saveCache(cache)
}

main().catch(err => {
  console.error('执行失败:', err)
  process.exit(1)
})
