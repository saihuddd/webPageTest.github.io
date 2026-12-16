/**
 * 中文日历数据层：农历 / 传统节日 / 二十四节气 / 法定节假日 / 调休补班
 * ---------------------------------------------------------------------------
 * 两类数据的职责严格分开，互不覆盖：
 *
 *  1) 天文历法类（本地计算，无网络请求，结果确定）
 *     - 农历日期、农历节日（春节、元宵、端午、七夕、中秋、重阳、腊八、小年…）
 *     - 除夕：按「农历腊月最后一天」推导，自动适配大小月（廿九 / 三十）
 *     - 二十四节气：取 solarlunar 已验证的 isTerm / term 字段
 *
 *  2) 政府公告类（在线获取）
 *     - 国务院公布的放假日期与调休补班日期，无法由农历推算。
 *     - 数据源 NateScarlet/holiday-cn 的年度 JSON，属社区对国务院公告的整理结果，
 *       不是政府官方 API，公告发布后可能存在更新延迟。
 *     - 校验失败或请求失败时回退到 localStorage 缓存；无缓存时不影响农历与节气显示。
 *
 * 依赖：window.solarlunar（solarlunar@3.x，UMD 版本）。缺失时农历相关字段返回空字符串，
 * 不会返回看似有效的错误日期。
 */
(function (global) {
    'use strict';

    var SOURCE_ID = 'NateScarlet/holiday-cn';
    var SOURCE_BASE = 'https://cdn.jsdelivr.net/gh/' + SOURCE_ID + '@master/';
    var CACHE_PREFIX = 'cn-calendar-holiday:v1:';
    var CACHE_TTL = 12 * 60 * 60 * 1000; // 12 小时后尝试联网刷新，失败仍可用旧缓存
    var REQUEST_TIMEOUT = 8000;
    var MIN_YEAR = 1900; // solarlunar 支持范围
    var MAX_YEAR = 2100;

    // 农历节日：key 为「农历月-农历日」
    var LUNAR_FESTIVALS = {
        '1-1': '春节',
        '1-15': '元宵节',
        '2-2': '龙抬头',
        '5-5': '端午节',
        '7-7': '七夕节',
        '7-15': '中元节',
        '8-15': '中秋节',
        '9-9': '重阳节',
        '12-8': '腊八节',
        '12-23': '小年',
        '12-24': '小年'
    };

    // 公历固定节日：key 为「MM-DD」
    var SOLAR_FESTIVALS = {
        '01-01': '元旦',
        '02-14': '情人节',
        '05-01': '劳动节',
        '10-01': '国庆节',
        '10-31': '万圣节',
        '12-25': '圣诞节'
    };

    // 既是节气又是节日的名字
    var TERM_FESTIVALS = {
        '清明': '清明节'
    };

    var STATUS_TEXT = {
        loading: '正在获取节假日数据…',
        network: '节假日数据已更新',
        cache: '节假日数据已更新（本机缓存）',
        stale: '在线获取失败，使用本机缓存',
        failed: '节假日数据暂不可用；农历与节气仍可计算'
    };

    var pad2 = function (n) {
        return String(n).padStart(2, '0');
    };

    // solarlunar 各版本的全局挂载名不同：1.x 挂 window.solarlunar，3.x 的 UMD 挂
    // window.solarLunar 且真正的方法在 .default 里。这里统一解析，避免锁死某个构建产物。
    var getLib = function () {
        var candidates = [global.solarlunar, global.solarLunar, global.SolarLunar];
        for (var i = 0; i < candidates.length; i += 1) {
            var candidate = candidates[i];
            if (!candidate) continue;
            if (typeof candidate.solar2lunar === 'function') return candidate;
            if (candidate.default && typeof candidate.default.solar2lunar === 'function') return candidate.default;
        }
        return null;
    };

    // 农历计算：任何异常都返回 null，避免出现看似正确的错误结果
    var safeLunar = function (y, m, d) {
        var lib = getLib();
        if (!lib) return null;
        if (y < MIN_YEAR || y > MAX_YEAR) return null;
        try {
            var info = lib.solar2lunar(y, m, d);
            return info && typeof info === 'object' ? info : null;
        } catch (err) {
            console.warn('农历计算失败，已跳过该日期：', err);
            return null;
        }
    };

    var EMPTY_INFO = {
        lunar: '',
        lunarFull: '',
        festival: '',
        solarTerm: '',
        lunarMonth: 0,
        lunarDay: 0
    };

    // 日历渲染时会频繁取同一天的信息，做一层轻量记忆
    var memo = new Map();
    var MEMO_LIMIT = 1000;

    /**
     * 单个公历日期的日历信息（纯本地计算）
     * @param {Date} date 使用本地时区的年月日，不经过 UTC 字符串，避免跨日偏移
     * @returns {{lunar:string, lunarFull:string, festival:string, solarTerm:string, lunarMonth:number, lunarDay:number}}
     */
    function getDayInfo(date) {
        if (!(date instanceof Date) || Number.isNaN(date.getTime())) {
            return Object.assign({}, EMPTY_INFO);
        }

        var y = date.getFullYear();
        var m = date.getMonth() + 1;
        var d = date.getDate();
        var memoKey = y + '-' + pad2(m) + '-' + pad2(d);
        if (memo.has(memoKey)) return memo.get(memoKey);

        var info = safeLunar(y, m, d);
        var lunarMonth = info ? Number(info.lMonth) || 0 : 0;
        var lunarDay = info ? Number(info.lDay) || 0 : 0;
        var monthCn = info && info.monthCn ? String(info.monthCn) : '';
        var dayCn = info && info.dayCn ? String(info.dayCn) : '';

        // 农历初一显示月份名（九月），其余显示初几（廿三）
        var lunar = '';
        if (dayCn) lunar = dayCn === '初一' ? monthCn : dayCn;

        // 节日优先级：农历节日 > 公历固定节日 > 除夕 > 节气派生的节日
        var festival = '';
        if (lunarMonth && lunarDay) {
            festival = LUNAR_FESTIVALS[lunarMonth + '-' + lunarDay] || '';
        }
        if (!festival) {
            festival = SOLAR_FESTIVALS[pad2(m) + '-' + pad2(d)] || '';
        }
        if (!festival && lunarMonth === 12 && lunarDay) {
            // 除夕：次日为农历正月初一，则当日为腊月最后一天（自动适配廿九 / 三十）
            var next = new Date(y, m - 1, d + 1);
            var nextInfo = safeLunar(next.getFullYear(), next.getMonth() + 1, next.getDate());
            if (nextInfo && Number(nextInfo.lMonth) === 1 && Number(nextInfo.lDay) === 1) {
                festival = '除夕';
            }
        }

        var solarTerm = info && info.isTerm && info.term ? String(info.term) : '';
        if (!festival && solarTerm && TERM_FESTIVALS[solarTerm]) {
            festival = TERM_FESTIVALS[solarTerm];
        }

        var result = {
            lunar: lunar,
            lunarFull: monthCn + dayCn,
            festival: festival,
            solarTerm: solarTerm,
            lunarMonth: lunarMonth,
            lunarDay: lunarDay
        };

        if (memo.size >= MEMO_LIMIT) memo.clear();
        memo.set(memoKey, result);
        return result;
    }

    /**
     * 从已加载的节假日数据中取某天记录
     * @param {Object} days 形如 { 'YYYY-MM-DD': { name, isOffDay } }
     * @param {string} dateStr
     */
    function lookupHoliday(days, dateStr) {
        if (!days || typeof days !== 'object' || !dateStr) return null;
        var item = days[dateStr];
        if (!item || typeof item !== 'object') return null;
        return {
            name: String(item.name || ''),
            isOffDay: item.isOffDay === true
        };
    }

    // 「2026-13-01」这类格式合法但日期不存在的记录也要挡掉
    function isRealDate(dateStr) {
        var match = /^(\d{4})-(\d{2})-(\d{2})$/.exec(dateStr);
        if (!match) return false;
        var y = Number(match[1]);
        var m = Number(match[2]);
        var d = Number(match[3]);
        if (m < 1 || m > 12 || d < 1 || d > 31) return false;
        var probe = new Date(y, m - 1, d);
        return probe.getFullYear() === y && probe.getMonth() === m - 1 && probe.getDate() === d;
    }

    // 第三方数据属外部输入，逐项校验：日期真实存在、名称非空、isOffDay 必须是布尔
    function sanitizeDays(raw) {
        var map = Object.create(null);
        if (!raw || typeof raw !== 'object') return map;

        Object.keys(raw).forEach(function (dateStr) {
            if (!isRealDate(dateStr)) return;
            var item = raw[dateStr];
            if (!item || typeof item !== 'object') return;
            var name = typeof item.name === 'string' ? item.name.trim().slice(0, 20) : '';
            if (!name) return;
            if (typeof item.isOffDay !== 'boolean') return;
            map[dateStr] = { name: name, isOffDay: item.isOffDay };
        });

        return map;
    }

    function normalizePayload(payload, year) {
        if (!payload || typeof payload !== 'object') {
            throw new Error('数据格式异常：根节点不是对象');
        }
        if (payload.year != null && Number(payload.year) !== Number(year)) {
            throw new Error('数据年份不匹配：期望 ' + year + '，实际 ' + payload.year);
        }
        if (!Array.isArray(payload.days)) {
            throw new Error('数据格式异常：缺少 days 数组');
        }

        var raw = Object.create(null);
        payload.days.forEach(function (item) {
            if (!item || typeof item !== 'object') return;
            var date = typeof item.date === 'string' ? item.date.trim() : '';
            var match = /^(\d{4})-(\d{2})-(\d{2})$/.exec(date);
            if (!match || Number(match[1]) !== Number(year)) return;
            raw[date] = item;
        });

        var map = sanitizeDays(raw);
        if (!Object.keys(map).length) {
            throw new Error('数据校验未通过：没有可用的日期记录');
        }
        return map;
    }

    var storage = function () {
        try {
            return global.localStorage || null;
        } catch (err) {
            return null; // 隐私模式下访问 localStorage 本身就可能抛错
        }
    };

    function cacheKey(year) {
        return CACHE_PREFIX + year;
    }

    function readCache(year) {
        var store = storage();
        if (!store) return null;
        try {
            var raw = store.getItem(cacheKey(year));
            if (!raw) return null;
            var obj = JSON.parse(raw);
            if (!obj || typeof obj !== 'object') return null;
            if (Number(obj.year) !== Number(year)) return null;
            var days = sanitizeDays(obj.days);
            if (!Object.keys(days).length) return null;
            return {
                savedAt: Number(obj.savedAt) || 0,
                source: String(obj.source || ''),
                days: days
            };
        } catch (err) {
            return null;
        }
    }

    function writeCache(year, days) {
        var store = storage();
        if (!store) return;
        try {
            store.setItem(cacheKey(year), JSON.stringify({
                savedAt: Date.now(),
                source: SOURCE_ID,
                year: Number(year),
                days: days
            }));
        } catch (err) {
            // 配额超限或隐私模式：缓存失败不影响页面，只是失去离线回退
            console.warn('节假日缓存写入失败：', err);
        }
    }

    function fetchWithTimeout(url) {
        if (typeof global.fetch !== 'function') {
            return Promise.reject(new Error('当前环境不支持 fetch'));
        }
        var controller = typeof global.AbortController === 'function' ? new global.AbortController() : null;
        var timer = controller ? setTimeout(function () { controller.abort(); }, REQUEST_TIMEOUT) : null;

        return global.fetch(url, controller ? { signal: controller.signal } : undefined)
            .then(function (res) {
                if (timer) clearTimeout(timer);
                if (!res.ok) throw new Error('HTTP ' + res.status);
                return res.json();
            })
            .catch(function (err) {
                if (timer) clearTimeout(timer);
                throw err;
            });
    }

    /**
     * 获取指定年份的法定节假日与调休补班数据
     * @param {number} year
     * @param {{force?:boolean}} [options] force=true 时忽略缓存有效期强制联网
     * @returns {Promise<{year:number, days:Object, status:string, savedAt:number, error:Error|null}>}
     *   status: network | cache | stale | failed
     */
    function loadYear(year, options) {
        var y = Number(year);
        var opts = options || {};

        if (!Number.isInteger(y) || y < MIN_YEAR || y > MAX_YEAR) {
            return Promise.resolve({
                year: y,
                days: {},
                status: 'failed',
                savedAt: 0,
                error: new Error('年份超出支持范围：' + year)
            });
        }

        var cached = readCache(y);
        var fresh = cached && (Date.now() - cached.savedAt) < CACHE_TTL;

        if (cached && fresh && !opts.force) {
            return Promise.resolve({ year: y, days: cached.days, status: 'cache', savedAt: cached.savedAt, error: null });
        }

        return fetchWithTimeout(SOURCE_BASE + y + '.json')
            .then(function (payload) {
                var days = normalizePayload(payload, y);
                writeCache(y, days);
                return { year: y, days: days, status: 'network', savedAt: Date.now(), error: null };
            })
            .catch(function (err) {
                if (cached) {
                    return { year: y, days: cached.days, status: 'stale', savedAt: cached.savedAt, error: err };
                }
                return { year: y, days: {}, status: 'failed', savedAt: 0, error: err };
            });
    }

    // 清空所有年份的节假日缓存
    function clearCache() {
        var store = storage();
        if (!store) return 0;
        var removed = 0;
        try {
            for (var i = store.length - 1; i >= 0; i -= 1) {
                var key = store.key(i);
                if (key && key.indexOf(CACHE_PREFIX) === 0) {
                    store.removeItem(key);
                    removed += 1;
                }
            }
        } catch (err) {
            console.warn('节假日缓存清理失败：', err);
        }
        return removed;
    }

    global.ChineseCalendar = {
        SOURCE_ID: SOURCE_ID,
        CACHE_PREFIX: CACHE_PREFIX,
        STATUS_TEXT: STATUS_TEXT,
        getDayInfo: getDayInfo,
        lookupHoliday: lookupHoliday,
        loadYear: loadYear,
        clearCache: clearCache
    };
})(typeof globalThis !== 'undefined' ? globalThis : this);
