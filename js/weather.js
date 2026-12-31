/**
 * 今日天气数据层（Open-Meteo，无需 API Key）
 * - 地点固定为「苏州市三香路1055号 · 苏州大学附属第二医院三香路院区」
 * - 只取当天：当前气温/体感/湿度/风速 + 当日最高最低 + 逐小时天气代码
 * - 提醒只看「现在之后」的逐小时预报：daily.weather_code 是全天最重天气（可能发生在凌晨），
 *   不能用它来判断接下来会不会下雪下雨，否则会出现「晴 · 今日中雪」这种自相矛盾的说法
 * - 附一条与天气匹配的出行提示（雪/雨/雾/风/冷热/温差）
 * - 30 分钟缓存；断网或接口失败时回退旧缓存，绝不返回看似正常的空数据
 *
 * 对外：window.WeatherInfo = { LOCATION, SOURCE_ID, getCached, load, clearCache }
 */
(function (global) {
    'use strict';

    var LOCATION = {
        label: '苏州市三香路1055号 苏大附二院三香路院区',
        short: '三香路院区',
        latitude: 31.2973,
        longitude: 120.58
    };

    var SOURCE_ID = 'open-meteo';
    var CACHE_KEY = 'weather-open-meteo:v2';
    var CACHE_TTL = 30 * 60 * 1000;
    var API_URL = 'https://api.open-meteo.com/v1/forecast';

    // WMO 天气代码 → 中文
    var WEATHER_TEXT = {
        0: '晴', 1: '晴间多云', 2: '多云', 3: '阴',
        45: '雾', 48: '雾凇',
        51: '小毛毛雨', 53: '毛毛雨', 55: '大毛毛雨', 56: '冻毛毛雨', 57: '强冻毛毛雨',
        61: '小雨', 63: '中雨', 65: '大雨', 66: '冻雨', 67: '强冻雨',
        71: '小雪', 73: '中雪', 75: '大雪', 77: '米雪',
        80: '小阵雨', 81: '阵雨', 82: '强阵雨',
        85: '小阵雪', 86: '阵雪',
        95: '雷阵雨', 96: '雷阵雨伴冰雹', 99: '强雷阵雨伴冰雹'
    };

    var WEATHER_ICON = {
        0: '☀️', 1: '🌤️', 2: '⛅', 3: '☁️',
        45: '🌫️', 48: '🌫️',
        51: '🌦️', 53: '🌦️', 55: '🌧️', 56: '🌧️', 57: '🌧️',
        61: '🌦️', 63: '🌧️', 65: '🌧️', 66: '🌧️', 67: '🌧️',
        71: '🌨️', 73: '🌨️', 75: '❄️', 77: '❄️',
        80: '🌦️', 81: '🌧️', 82: '⛈️',
        85: '🌨️', 86: '❄️',
        95: '⛈️', 96: '⛈️', 99: '⛈️'
    };

    var SNOW_CODES = [71, 73, 75, 77, 85, 86];
    var RAIN_CODES = [51, 53, 55, 56, 57, 61, 63, 65, 66, 67, 80, 81, 82, 95, 96, 99];
    var FOG_CODES = [45, 48];

    // 需要提醒的代码，以及「谁更值得提醒」的优先级（雪 > 雨/雷 > 雾）
    var ALERT_RANK = {
        45: 10, 48: 11,
        51: 20, 53: 21, 55: 22, 56: 23, 57: 24,
        61: 25, 63: 26, 65: 27, 66: 28, 67: 29,
        80: 30, 81: 31, 82: 32, 95: 33, 96: 34, 99: 35,
        77: 40, 71: 41, 85: 42, 73: 45, 86: 46, 75: 50
    };
    // 往后看多少小时
    var AHEAD_HOURS = 12;

    /* ---------- iOS 风格内联图标（emoji 作为兜底） ---------- */
    var SUN = '<circle cx="12" cy="12" r="4.1" fill="var(--wx-sun,#FFB300)"/>'
        + '<g stroke="var(--wx-sun,#FFB300)" stroke-width="1.7" stroke-linecap="round">'
        + '<path d="M12 3.1v1.9M12 18.9v1.9M3.2 12h1.9M18.9 12h1.9"/>'
        + '<path d="M5.9 5.9l1.4 1.4M16.7 16.7l1.4 1.4M5.9 18.1l1.4-1.4M16.7 7.3l1.4-1.4"/>'
        + '</g>';
    var SUN_PEEK = '<circle cx="16.4" cy="8" r="3.1" fill="var(--wx-sun,#FFB300)"/>';
    var CLOUD_SMALL = '<g fill="var(--wx-cloud,#C7D3E3)">'
        + '<circle cx="9.4" cy="10.6" r="3.1"/><circle cx="13.5" cy="9.9" r="3.7"/>'
        + '<circle cx="16.3" cy="11.8" r="2.5"/><rect x="6.4" y="10.6" width="10.6" height="3.9" rx="1.95"/>'
        + '</g>';
    var CLOUD_BIG = '<g fill="var(--wx-cloud,#C7D3E3)">'
        + '<circle cx="9.6" cy="11.7" r="3.7"/><circle cx="14.4" cy="10.8" r="4.4"/>'
        + '<circle cx="17.6" cy="13.2" r="3"/><rect x="6.2" y="12.3" width="12" height="4.7" rx="2.35"/>'
        + '</g>';
    var CLOUD_DARK = '<g fill="var(--wx-cloud-dark,#93A4BA)">'
        + '<circle cx="9.4" cy="9.9" r="3.1"/><circle cx="13.5" cy="9.2" r="3.7"/>'
        + '<circle cx="16.3" cy="11.1" r="2.5"/><rect x="6.4" y="9.9" width="10.6" height="3.9" rx="1.95"/>'
        + '</g>';
    var FOG = '<g stroke="var(--wx-cloud-dark,#93A4BA)" stroke-width="1.7" stroke-linecap="round">'
        + '<path d="M6.8 15.4h10.4M8.6 18h8.8M7.4 20.5h9.2"/></g>';
    var BOLT = '<path d="M13 13.6l-2.7 4.2h2.2l-1.2 3.4 3.7-4.7h-2.3l1.2-2.9z" fill="var(--wx-bolt,#FFB300)"/>';

    function rainLines(count, len) {
        var out = '<g stroke="var(--wx-rain,#3E9BF5)" stroke-width="1.9" stroke-linecap="round">';
        for (var i = 0; i < count; i += 1) {
            var x = (8.6 + i * 2.6).toFixed(1);
            out += '<path d="M' + x + ' 16.1v' + len + '"/>';
        }
        return out + '</g>';
    }

    function drizzleDots() {
        var out = '<g fill="var(--wx-rain,#3E9BF5)">';
        for (var i = 0; i < 3; i += 1) {
            var x = (8.8 + i * 2.9).toFixed(1);
            out += '<circle cx="' + x + '" cy="17.4" r="0.95"/>';
        }
        return out + '</g>';
    }

    function snowFlakes(count) {
        var out = '<g stroke="var(--wx-snow,#7FBFF0)" stroke-width="1.45" stroke-linecap="round">';
        for (var i = 0; i < count; i += 1) {
            var x = +(8.4 + i * 2.9).toFixed(1);
            var y = 17.6;
            out += '<path d="M' + x + ' ' + (y - 1.6) + 'v3.2'
                + 'M' + (x - 1.4) + ' ' + (y - 0.8) + 'l2.8 1.6'
                + 'M' + (x + 1.4) + ' ' + (y - 0.8) + 'l-2.8 1.6"/>';
        }
        return out + '</g>';
    }

    // 每个天气代码对应一个图标，未覆盖的代码回退 emoji
    function buildIconSvg(code) {
        var body = '';
        if (code === 0) body = SUN;
        else if (code === 1 || code === 2) body = SUN_PEEK + CLOUD_SMALL;
        else if (code === 3) body = CLOUD_BIG;
        else if (code === 45 || code === 48) body = CLOUD_SMALL + FOG;
        else if (code >= 51 && code <= 57) body = CLOUD_SMALL + drizzleDots();
        else if (code === 61) body = CLOUD_SMALL + rainLines(2, 2);
        else if (code === 63) body = CLOUD_SMALL + rainLines(3, 2.4);
        else if (code === 65 || code === 66 || code === 67) body = CLOUD_SMALL + rainLines(4, 2.9);
        else if (code === 71 || code === 85) body = CLOUD_SMALL + snowFlakes(1);
        else if (code === 73 || code === 77) body = CLOUD_SMALL + snowFlakes(2);
        else if (code === 75 || code === 86) body = CLOUD_SMALL + snowFlakes(3);
        else if (code === 80) body = SUN_PEEK + CLOUD_SMALL + rainLines(2, 2);
        else if (code === 81) body = CLOUD_SMALL + rainLines(3, 2.2);
        else if (code === 82) body = CLOUD_DARK + rainLines(4, 2.9);
        else if (code === 95) body = CLOUD_DARK + BOLT;
        else if (code === 96 || code === 99) body = CLOUD_DARK + BOLT + drizzleDots();
        if (!body) return '';
        return '<svg class="wx-svg" viewBox="0 0 24 24" width="16" height="16" aria-hidden="true" focusable="false">'
            + body + '</svg>';
    }

    var STATUS = {
        network: '',
        cache: '（本机缓存）',
        stale: '（离线，显示上次数据）',
        failed: '天气暂不可用'
    };

    function isNum(value) {
        return typeof value === 'number' && isFinite(value);
    }

    function round(value) {
        return Math.round(value);
    }

    function tempText(value) {
        if (!isNum(value)) return '--';
        var rounded = round(value);
        return (rounded > 0 ? '' : '') + rounded + '℃';
    }

    function pickCode(code, fallback) {
        return isNum(code) && WEATHER_TEXT[code] ? code : fallback;
    }

    function anyIn(codes, set) {
        for (var i = 0; i < codes.length; i += 1) {
            if (set.indexOf(codes[i]) >= 0) return true;
        }
        return false;
    }

    function hourOf(isoTime) {
        var matched = typeof isoTime === 'string' ? /T(\d{2}):/.exec(isoTime) : null;
        return matched ? Number(matched[1]) : null;
    }

    /**
     * 从逐小时数据里切出「现在之后」那一段，供提醒使用
     * - aheadCodes：未来 AHEAD_HOURS 小时的天气代码
     * - pastSnow：今天已经过去的小时里有没有下过雪（用来解释路上为什么湿）
     * - worst：未来最值得提醒的代码及其起始小时
     */
    function scanHours(hourly, nowIso) {
        var result = { aheadCodes: [], aheadProb: null, aheadCount: 0, pastSnow: false, worst: null, worstAt: null };
        if (!hourly || !Array.isArray(hourly.time) || !Array.isArray(hourly.weather_code)) return result;
        var now = typeof nowIso === 'string' && nowIso ? nowIso : (hourly.time[0] || '');
        var probs = Array.isArray(hourly.precipitation_probability) ? hourly.precipitation_probability : [];
        for (var i = 0; i < hourly.time.length; i += 1) {
            var time = hourly.time[i];
            var code = hourly.weather_code[i];
            if (typeof time !== 'string') continue;
            if (time < now) {
                if (SNOW_CODES.indexOf(code) >= 0) result.pastSnow = true;
                continue;
            }
            if (result.aheadCount < AHEAD_HOURS) {
                result.aheadCount += 1;
                if (isNum(code)) result.aheadCodes.push(code);
                if (isNum(probs[i])) {
                    result.aheadProb = result.aheadProb === null ? probs[i] : Math.max(result.aheadProb, probs[i]);
                }
            }
            if (!isNum(code) || ALERT_RANK[code] === undefined) continue;
            if (result.worst === null || ALERT_RANK[code] > ALERT_RANK[result.worst]) {
                result.worst = code;
                result.worstAt = time;
            }
        }
        return result;
    }

    function buildTips(current, daily, hours) {
        var tips = [];
        var curCode = current.code;
        var ahead = (hours && hours.aheadCodes) || [];
        var hasSnow = SNOW_CODES.indexOf(curCode) >= 0 || anyIn(ahead, SNOW_CODES);
        var hasRain = RAIN_CODES.indexOf(curCode) >= 0 || anyIn(ahead, RAIN_CODES);
        var hasFog = FOG_CODES.indexOf(curCode) >= 0 || anyIn(ahead, FOG_CODES);

        if (hasSnow) {
            tips.push('雪天路滑，走路骑车都慢一点');
        } else if (hasRain) {
            tips.push('有雨，出门记得带伞');
        } else if (hasFog) {
            tips.push('有雾，能见度低，注意安全');
        } else if (hours && hours.pastSnow) {
            tips.push('早些时候下过雪，路面可能有点滑');
        } else if (hours && isNum(hours.aheadProb) && hours.aheadProb >= 60) {
            tips.push('之后降水概率高，带把伞更稳妥');
        } else if (!hours && isNum(daily.precipProb) && daily.precipProb >= 60) {
            tips.push('今天降水概率高，带把伞更稳妥');
        }

        if (isNum(current.wind)) {
            if (current.wind >= 39) tips.push('风很大，注意防风保暖');
            else if (current.wind >= 20) tips.push('风有点大，多穿一件');
        }

        if (isNum(current.temp)) {
            if (current.temp <= 0) tips.push('零下气温，注意保暖防滑');
            else if (current.temp <= 8) tips.push('天冷，记得穿厚一点');
            else if (current.temp >= 32) tips.push('天气炎热，注意补水防晒');
        }

        if (isNum(daily.max) && isNum(daily.min) && (daily.max - daily.min) >= 10) {
            tips.push('早晚温差大，方便穿脱的衣服更合适');
        }

        if (isNum(current.feels) && isNum(current.temp) && (current.temp - current.feels) >= 4) {
            tips.push('体感比气温更冷，注意添衣');
        }

        if (!tips.length) tips.push('天气不错，正常出行就行');
        return tips.slice(0, 3);
    }

    function buildResult(raw, status, savedAt) {
        var cur = (raw && raw.current) || {};
        var daily = (raw && raw.daily) || {};
        var current = {
            temp: isNum(cur.temperature_2m) ? cur.temperature_2m : null,
            feels: isNum(cur.apparent_temperature) ? cur.apparent_temperature : null,
            humidity: isNum(cur.relative_humidity_2m) ? cur.relative_humidity_2m : null,
            wind: isNum(cur.wind_speed_10m) ? cur.wind_speed_10m : null,
            code: pickCode(cur.weather_code, 0)
        };
        var today = {
            max: Array.isArray(daily.temperature_2m_max) && isNum(daily.temperature_2m_max[0]) ? daily.temperature_2m_max[0] : null,
            min: Array.isArray(daily.temperature_2m_min) && isNum(daily.temperature_2m_min[0]) ? daily.temperature_2m_min[0] : null,
            code: Array.isArray(daily.weather_code) ? pickCode(daily.weather_code[0], current.code) : current.code,
            precipProb: Array.isArray(daily.precipitation_probability_max) && isNum(daily.precipitation_probability_max[0])
                ? daily.precipitation_probability_max[0]
                : null
        };

        var text = WEATHER_TEXT[current.code] || '';
        var icon = WEATHER_ICON[current.code] || '🌡️';
        var hours = scanHours(raw && raw.hourly, cur.time);
        var tips = buildTips(current, today, hours);
        var range = (today.min !== null && today.max !== null)
            ? (round(today.min) + '~' + round(today.max) + '℃')
            : '';
        var feel = current.feels !== null ? ('体感 ' + tempText(current.feels)) : '';
        // 气温已单独用大号字显示，这里不再重复「3℃」，只保留描述、体感、区间与提示
        var summaryParts = [text, feel, range].filter(Boolean);
        // 只有「接下来真的会下雪/下雨/起雾」才补一句，并带上起始小时；不再用全天最重的代码
        if (hours.worst !== null && WEATHER_TEXT[hours.worst]) {
            var atHour = hourOf(hours.worstAt);
            if (atHour !== null) {
                summaryParts.push((atHour < 10 ? '0' + atHour : String(atHour)) + '时起有' + WEATHER_TEXT[hours.worst]);
            }
        }
        summaryParts.push(tips.join(' · '));

        return {
            status: status,
            savedAt: savedAt || 0,
            label: LOCATION.label,
            place: LOCATION.short,
            temp: current.temp,
            tempText: tempText(current.temp),
            feels: current.feels,
            humidity: current.humidity,
            wind: current.wind,
            text: text,
            icon: icon,
            iconSvg: buildIconSvg(current.code),
            code: current.code,
            max: today.max,
            min: today.min,
            precipProb: today.precipProb,
            tips: tips,
            summary: summaryParts.filter(Boolean).join(' · '),
            statusText: STATUS[status] || '',
            error: ''
        };
    }

    function emptyResult(status, error) {
        var result = buildResult(null, status, 0);
        result.error = error || '';
        return result;
    }

    function readCache() {
        try {
            var raw = global.localStorage.getItem(CACHE_KEY);
            if (!raw) return null;
            var parsed = JSON.parse(raw);
            if (!parsed || typeof parsed !== 'object' || !parsed.savedAt || !parsed.raw) return null;
            if (!isNum(parsed.savedAt)) return null;
            return parsed;
        } catch (error) {
            return null;
        }
    }

    function writeCache(raw) {
        try {
            global.localStorage.setItem(CACHE_KEY, JSON.stringify({ savedAt: Date.now(), source: SOURCE_ID, raw: raw }));
        } catch (error) {
            console.warn('[weather] 写入缓存失败：', error);
        }
    }

    function buildUrl() {
        var params = [
            'latitude=' + LOCATION.latitude,
            'longitude=' + LOCATION.longitude,
            'current=temperature_2m,relative_humidity_2m,apparent_temperature,weather_code,wind_speed_10m',
            'daily=temperature_2m_max,temperature_2m_min,weather_code,precipitation_probability_max',
            'hourly=weather_code,precipitation_probability',
            'timezone=Asia%2FShanghai',
            'forecast_days=1'
        ];
        return API_URL + '?' + params.join('&');
    }

    function fetchJson(url) {
        var controller = typeof AbortController === 'function' ? new AbortController() : null;
        var timer = controller ? setTimeout(function () { controller.abort(); }, 9000) : null;
        var options = controller ? { signal: controller.signal, cache: 'no-store' } : { cache: 'no-store' };
        return global.fetch(url, options).then(function (response) {
            if (!response.ok) throw new Error('HTTP ' + response.status);
            return response.json();
        }).then(function (data) {
            if (timer) clearTimeout(timer);
            if (!data || !data.current || typeof data.current !== 'object') {
                throw new Error('天气数据格式不正确');
            }
            return data;
        }).catch(function (error) {
            if (timer) clearTimeout(timer);
            throw error;
        });
    }

    function getCached() {
        var cached = readCache();
        if (!cached) return null;
        var fresh = (Date.now() - cached.savedAt) < CACHE_TTL;
        return buildResult(cached.raw, fresh ? 'cache' : 'stale', cached.savedAt);
    }

    function load(options) {
        var force = Boolean(options && options.force);
        var cached = readCache();
        var fresh = cached && (Date.now() - cached.savedAt) < CACHE_TTL;
        if (fresh && !force) {
            return Promise.resolve(buildResult(cached.raw, 'cache', cached.savedAt));
        }
        return fetchJson(buildUrl()).then(function (data) {
            writeCache(data);
            return buildResult(data, 'network', Date.now());
        }).catch(function (error) {
            console.warn('[weather] 天气获取失败：', error);
            if (cached) {
                var result = buildResult(cached.raw, 'stale', cached.savedAt);
                result.error = String(error && error.message || error);
                return result;
            }
            return emptyResult('failed', String(error && error.message || error));
        });
    }

    function clearCache() {
        try {
            global.localStorage.removeItem(CACHE_KEY);
        } catch (error) {
            console.warn('[weather] 清理缓存失败：', error);
        }
    }

    global.WeatherInfo = {
        LOCATION: LOCATION,
        SOURCE_ID: SOURCE_ID,
        STATUS_TEXT: STATUS,
        getCached: getCached,
        load: load,
        clearCache: clearCache,
        // 供调试/预览：按天气代码取 SVG 图标
        iconFor: buildIconSvg
    };
})(typeof window !== 'undefined' ? window : this);
