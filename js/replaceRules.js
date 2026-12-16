// 班次替换规则（内置默认 26 条，可在页面「排班规则管理」里修改后存云端）
const DEFAULT_RULES = {
        "备1": "备1-可休",
        "十四": "十四 8:00~16:45",
        "夜": "夜 22:00~7:00",
        "晚": "晚 15:00~22:30",
        "早": "早 7:00~15:00",
        "中": "中 15:00~22:00",
        "四": "四 8:00~16:45",
        "五": "五 8:00~12:00",
        "二": "二 8:00~16:45",
        "三": "三 8:00~16:45",
        "九": "九 8:00~16:45",
        "十": "十 8:00~16:45",
        "1": "1 7:15~15:00",
        "2": "2 7:15~15:00",
        "3": "3 7:30-17:15",
        "4": "4 8:00~17:15",
        "5": "5 7:30~16:45",
        "6": "6 8:00~16:45",
        "7": "7 8:30~17:15",
        "9": "9 7:30~16:55",
        "15": "15 8:00~12:00",
        "西": "西 8:00~12:00",
        "备": "备 7:30~16:30",
        "帮": "帮 8:30~16:15",
        "休": "休息",
        "工": "工休"
};

const ReplaceRules = {
    rules: { ...DEFAULT_RULES },

    // 应用替换规则
    applyRules(text) {
        if (text === undefined || text === null) {
            return '';
        }

        let result = String(text);
        const escapeRegExp = value => value.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');

        Object.entries(this.rules)
            .sort((a, b) => b[0].length - a[0].length) // 长的规则先替换
            .forEach(([key, value]) => {
                const pattern = `(?<!\\S)${escapeRegExp(key)}(?!\\S)`;
                const regex = new RegExp(pattern, 'g');
                result = result.replace(regex, value);
            });
        return result;
    },

    // 保存规则到本地存储
    saveRules() {
        localStorage.setItem('replaceRules', JSON.stringify(this.rules));
    },

    // 从本地存储加载规则
    // 空对象或非法值一律忽略，避免把内置默认规则覆盖成空白
    loadRules() {
        const saved = localStorage.getItem('replaceRules');
        if (!saved) return;
        try {
            const parsed = JSON.parse(saved);
            const usable = parsed && typeof parsed === 'object' && !Array.isArray(parsed) &&
                Object.keys(parsed).length > 0 &&
                Object.values(parsed).every(v => typeof v === 'string' && v.trim());
            if (usable) {
                this.rules = parsed;
            } else {
                console.warn('本地排班规则为空或格式不正确，已回退内置默认规则。');
                localStorage.removeItem('replaceRules');
            }
        } catch (error) {
            console.warn('本地排班规则解析失败，已回退内置默认规则：', error);
            localStorage.removeItem('replaceRules');
        }
    },
    // 内置默认规则（26 条），用于回退与初始化
    getDefaults() {
        return { ...DEFAULT_RULES };
    }
};

window.ReplaceRules = ReplaceRules;