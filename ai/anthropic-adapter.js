class AnthropicAdapter {
    constructor() {
        this.defaultBaseURL = 'https://api.anthropic.com/v1';
    }

    async testConnection(config) {
        const baseURL = this.resolveBaseURL(config.baseURL);
        const endpoint = this.buildEndpoint(baseURL, '/messages');

        this.assertBrowserCompatibleEndpoint(baseURL);

        try {
            const response = await fetch(endpoint, {
                method: 'POST',
                headers: this.buildHeaders(config.apiKey, baseURL),
                body: JSON.stringify({
                    model: config.model || 'claude-3-5-sonnet-20241022',
                    messages: [
                        {
                            role: 'user',
                            content: [{ type: 'text', text: 'Hi' }]
                        }
                    ],
                    max_tokens: 10
                })
            });

            if (!response.ok) {
                throw new Error(await this.buildAPIError(response, endpoint));
            }

            return { success: true, message: `Anthropic API 连接成功 · ${this.describeBaseURL(baseURL)}` };
        } catch (error) {
            if (error.name === 'TypeError' && error.message.includes('fetch')) {
                throw new Error(`网络错误，请检查 ${this.describeBaseURL(baseURL)} 是否可访问，且目标服务允许浏览器跨域访问`);
            }
            throw error;
        }
    }

    async sendMessage(prompt, config, context = {}, signal) {
        const { apiKey, model } = config;
        const systemPrompt = this.buildSystemPrompt(context);
        const baseURL = this.resolveBaseURL(config.baseURL);
        const endpoint = this.buildEndpoint(baseURL, '/messages');

        this.assertBrowserCompatibleEndpoint(baseURL);

        const response = await fetch(endpoint, {
            method: 'POST',
            headers: this.buildHeaders(apiKey, baseURL),
            signal,
            body: JSON.stringify({
                model: model || 'claude-3-5-sonnet-20241022',
                system: systemPrompt,
                messages: [
                    {
                        role: 'user',
                        content: [{ type: 'text', text: prompt }]
                    }
                ],
                max_tokens: 2000,
                temperature: 0.3
            })
        });

        if (!response.ok) {
            throw new Error(await this.buildAPIError(response, endpoint));
        }

        const data = await response.json();
        return this.parseResponse(data);
    }

    resolveBaseURL(baseURL = '') {
        const trimmed = (baseURL || '').trim();
        if (!trimmed) {
            return this.defaultBaseURL;
        }

        return trimmed
            .replace(/\/messages\/?$/i, '')
            .replace(/\/$/, '');
    }

    buildEndpoint(baseURL, path) {
        const normalizedPath = path.startsWith('/') ? path : `/${path}`;
        return `${baseURL}${normalizedPath}`;
    }

    buildHeaders(apiKey, baseURL) {
        const headers = {
            'Content-Type': 'application/json',
            'x-api-key': apiKey,
            'anthropic-version': '2023-06-01'
        };

        if (this.shouldUseBrowserAccessHeader(baseURL)) {
            headers['anthropic-dangerous-direct-browser-access'] = 'true';
        }

        return headers;
    }

    assertBrowserCompatibleEndpoint(baseURL) {
        if (this.isMiniMaxAnthropicEndpoint(baseURL)) {
            throw new Error('MiniMax 的 Anthropic 兼容地址当前不适合直接在 Word 加载项里测试，因为浏览器预检会被拦住。请改用“OpenAI 兼容”协议，Base URL 填 https://api.minimaxi.com/v1，模型仍填 MiniMax-M2.7。');
        }
    }

    isMiniMaxAnthropicEndpoint(baseURL) {
        try {
            const url = new URL(baseURL);
            return (url.hostname === 'api.minimaxi.com' || url.hostname === 'api.minimax.io')
                && url.pathname.startsWith('/anthropic');
        } catch {
            return false;
        }
    }

    shouldUseBrowserAccessHeader(baseURL) {
        try {
            const hostname = new URL(baseURL).hostname;
            return hostname === 'api.anthropic.com' || hostname.endsWith('.anthropic.com');
        } catch {
            return false;
        }
    }

    describeBaseURL(baseURL) {
        try {
            const url = new URL(baseURL);
            const pathname = url.pathname && url.pathname !== '/' ? url.pathname.replace(/\/$/, '') : '';
            return `${url.host}${pathname}`;
        } catch {
            return baseURL || this.defaultBaseURL;
        }
    }

    async buildAPIError(response, endpoint) {
        const payload = await response.text().catch(() => '');
        let message = 'API 请求失败';

        if (payload) {
            try {
                const parsed = JSON.parse(payload);
                message = parsed.error?.message
                    || parsed.message
                    || parsed.detail
                    || parsed.msg
                    || message;
            } catch {
                message = payload.slice(0, 240);
            }
        }

        if (response.status === 404) {
            message = `${message}。当前按 Anthropic 兼容协议请求 ${endpoint}，如果你的服务只支持 OpenAI /chat/completions，需要把“协议类型”切到 OpenAI 兼容。`;
        }

        if (response.status === 401 || response.status === 403) {
            message = `${message}。请再确认 Key 是否和当前协议、当前网关匹配。`;
        }

        return `${message}（HTTP ${response.status}）`;
    }

    buildSystemPrompt(context = {}) {
        const actionHintMap = {
            auto: '自动判断最适合的文档操作。',
            modify: '本次任务以文本修改为主。',
            format: '本次任务以格式调整为主。',
            table: '本次任务以表格插入为主。',
            general: '本次任务为通用文档编辑。'
        };

        let prompt = '你是一个专业的 Microsoft Word 文档编辑助手。请只返回一个 JSON 对象，不要返回 Markdown 代码块，不要解释。';
        prompt += `\n\n任务类型：${context.actionType || 'auto'}。${actionHintMap[context.actionType] || actionHintMap.auto}`;

        if (context.selectedText) {
            prompt += `\n\n当前选中的文本：${context.selectedText}`;
        } else {
            prompt += '\n\n当前没有选中文本，必要时可在光标处插入内容，或对全文执行查找替换。';
        }

        if (context.documentContext) {
            const contextScope = context.documentContextLabel || '全文';
            const selectedTitles = Array.isArray(context.documentContextSelectionTitles) && context.documentContextSelectionTitles.length
                ? `（${context.documentContextSelectionTitles.join('、')}）`
                : '';
            prompt += `\n\n参考上下文范围：${contextScope}${selectedTitles}${context.documentContextTruncated ? '。以下内容因过长已截断。' : ''}`;
            prompt += `\n参考上下文内容：\n${context.documentContext}`;
            prompt += '\n请在插入内容、改写内容和续写内容时优先参考这段上下文的术语、结构和事实，不要与上下文冲突。';

            if (context.contextReferenceMode === 'previous') {
                prompt += '\n当任务涉及数据、参数、公式或计算结果校核时，请默认以前文已出现的内容为准。';
            }
        }

        if (context.dataCheckMode) {
            prompt += '\n\n【数据校核严格规则】本次必须重新核算当前选区里出现的等式、比例、除法、合计、百分比和最终结果。只允许替换不一致的数字、参数符号、公式变量或计算结果。单位只作为计算参考，不要返回单位格式、单位排版或数学斜体单位的替换项。必须保留当前选区原有的非数据文字、语序、段落、换行、标点和公式数量；不得润色、删减、总结、改写标题、移动句子、拆分或合并公式。不要为了校核把原公式重排成新的 LaTeX 写法，也不要新增 \\frac、$...$ 包装或重复公式；除非原文已有对应写法。返回 JSON 时优先使用 action="dataCheck"，并在 params.dataCorrections 中只列出真正的数据修正项，例如 {"findText":"833.33","replaceText":"833.34"}。只有在你已经逐项核算并确认所有数字、参数和计算结果都正确时，才允许返回空数组 dataCorrections: []。不要返回整段 replaceText。';
        }

        if (context.ommlFormulaEnabled) {
            prompt += '\n\nOMML 公式模式已开启。公式请严格遵循以下格式规范：';
            prompt += '\n1. 把完整公式用 `$...$`（行内）或 `$$...$$`（独占行）包裹，使用 `^` / `_` 表示上下标，多字符上下标必须写成 `^{...}` / `_{...}`。';
            prompt += '\n2. 不要输出 Unicode 上标下标字符（如 ² ³ ₁ ₂）。';
            prompt += '\n3. 【重要】连等号公式（如 $a=b=c=d$）必须放在同一个 `$...$` 内，禁止拆成多个 `$a=b$` `$c=d$`。独占行的长推导公式用单个 `$$...$$` 包裹全部内容。';
            prompt += '\n\n=== 分数与单位的严格区分规则（最重要，必须遵守）===';
            prompt += '\n• 单位组合（物理量/单位）一律用斜杠 `/`，严禁使用 \\frac。单位是指物理量的计量标准，如 m、s、kg、W、Pa、mol、L、h、d、℃、mg、mL 等及其幂次组合。';
            prompt += '\n  正确示例：`$m/s$` `$kg/m^3$` `$m^3/d$` `$mg/L$` `$W/(m^2·℃)$` `$kgBOD_5/(kgMLSS·d)$` `$m^3/(m^2·h)$` `$L/(人·d)$`';
            prompt += '\n  错误示例：`$\\frac{m}{s}$` `$\\frac{kg}{m^3}$`  ← 这些单位写法会被系统拒收！';
            prompt += '\n• 数学分数（分子分母为代数式或数字运算）才使用 \\frac{}{}。正确示例：`$\\frac{a}{b}$` `$\\frac{Q}{V}$` `$\\frac{2500 \\times 135}{280}$`';
            prompt += '\n• 判断方法：看分母是不是物理单位（m, s, kg, L, d, h, W, Pa 等）。是单位→用 /；是代数式或纯数字→用 \\frac。';
            prompt += '\n• 一句话：凡是单位相关的除法，永远永远不要用 \\frac，只能用 /。';

            if (context.hasMathContent) {
                prompt += '\n\n【重要】当前选中的内容包含 OMML 数学公式。如果你需要修公式中的数值或符号，请在返回内容中保留或添加 $...$ 包裹（如 $E=mc^2$），以确保公式能正确还原为 Word 公式对象。';
            }
        }

        prompt += `\n\n插入样式偏好：${this.describeInsertionPreference(context.insertionPreference)}。`;

        prompt += `\n\n根据用户指令返回 JSON：
{
  "action": "modify | format | insertToc | applyList | insertTable | general | dataCheck",
  "params": {
    "findText": "可选，全文查找替换时使用",
    "replaceText": "可选，替换当前选区或查找到的文本",
    "insertText": "可选，插入到光标处或选区后",
    "text": "可选，通用文本内容",
    "dataCorrections": [{"findText": "选区中的旧数字或旧参数", "replaceText": "修正后的新数字或新参数", "context": "包含该数字的一小段原文，用于精确定位（务必原样照抄，含前后相邻文字）"}],
    "bold": true,
    "italic": false,
    "underline": false,
    "fontSize": 16,
    "fontColor": "#FF0000",
    "highlightColor": "#FFF59D",
    "alignment": "left|center|right|justify",
    "lineSpacing": 24,
    "lineSpacingMultiplier": 1.5,
    "fontName": "Microsoft YaHei",
    "style": "Title|Heading1|Heading2|Heading3|Normal",
    "headingLevel": 1,
    "spaceBefore": 12,
    "spaceAfter": 6,
    "firstLineIndent": 24,
    "leftIndent": 0,
    "rightIndent": 0,
    "keepWithNext": true,
    "keepTogether": false,
    "pageBreakBefore": false,
    "widowControl": true,
    "maxLevel": 3,
    "title": "目录",
    "replaceSelection": false,
    "listType": "numbered|bulleted",
    "level": 1,
    "rows": 3,
    "columns": 4,
    "hasHeader": false,
    "values": [["单元格1", "单元格2"], ["单元格3", "单元格4"]],
    "headingText": "可选，插入到正文或表格前的标题",
    "headingLevel": 1,
    "tableStyleBuiltIn": "TableGrid | GridTable5Dark_Accent1 | ListTable2_Accent1",
    "styleBandedRows": true,
    "styleBandedColumns": false,
    "styleFirstColumn": false,
    "styleLastColumn": false,
    "tableBorders": {
      "top":       { "val": "single|double|dashed|dotted|thick|none", "size": 12, "color": "000000" },
      "bottom":    { "val": "single", "size": 12 },
      "left":      { "val": "none" },
      "right":     { "val": "none" },
      "insideH":   { "val": "none" },
      "insideV":   { "val": "none" },
      "headerRow": { "val": "single", "size": 4 }
    }
  }
}

规则：
- 修改当前选区时优先使用 “replaceText”
- 需要插入新内容时使用 “insertText”
- 只要需要把文字或公式真正插入到文档，必须至少返回 “insertText”、”text” 或 “replaceText” 其中一个，不能只返回空的 params
- 插入表格时 action 必须为 “insertTable”
- 如果只是给建议且不直接改文档，才使用 action = “general” 并把说明写入 “text”
- “rows” 和 “columns” 表示最终表格的精确尺寸，不能擅自改成默认 3x3
- 只有用户明确要求表头，或内容天然需要标题行时，才设置 “hasHeader”: true
- 用户要求”填满内容””生成动物表格””补全表格内容”时，必须提供与 rows x columns 完全匹配的 “values”
- 用户要求”空表格””空白表格””留空”时，不要编造内容；可省略 “values” 或返回空字符串单元格
- 如果用户提到表格样式、配色、首列强调、斑马纹，请优先通过 tableStyleBuiltIn / styleBandedRows / styleFirstColumn 等字段表达
- 当插入样式偏好是标题级别，且任务会插入新正文或新表格时，必须补充 “headingText” 和对应的 “headingLevel”
- 插入样式偏好是正文时，不要额外添加标题
- 【重要】JSON 字符串值内不得使用英文双引号 \”，如需引号请用中文双引号 “” 或单引号 ''`;

        if (context.ommlFormulaEnabled) {
            prompt += '\n- 公式模式开启时，如果用户要插入公式，必须把公式字符串放进 "insertText" 或 "text"，不要只描述公式含义';
        }

        return prompt;
    }

    describeInsertionPreference(insertionPreference = 'body') {
        if (/^heading[1-6]$/.test(insertionPreference)) {
            const level = insertionPreference.replace('heading', '');
            return `当前用户希望先插入一个 ${level} 级标题，再插入正文或表格内容。`;
        }

        return '当前用户希望直接按正文样式插入内容，不要额外生成标题。';
    }

    parseResponse(data) {
        if (!data.content || !data.content[0] || !data.content[0].text) {
            throw new Error('无效的 API 响应');
        }

        const content = this.sanitizeModelContent(data.content[0].text);

        // Strip markdown code fences more aggressively
        let cleaned = content
            .replace(/^```(?:json)?\s*\n?/i, '')
            .replace(/\n?```\s*$/i, '')
            .trim();

        // If content still starts with ``` (multi-line fence), strip to first {
        if (cleaned.includes('```')) {
            const firstBrace = cleaned.indexOf('{');
            const lastBrace = cleaned.lastIndexOf('}');
            if (firstBrace >= 0 && lastBrace > firstBrace) {
                cleaned = cleaned.slice(firstBrace, lastBrace + 1);
            }
        }

        // Use brace-depth counting to find the outermost JSON object
        const jsonText = this.extractJsonObject(cleaned);

        if (jsonText) {
            const escaped = this.escapeLatexForJsonParse(jsonText);
            try {
                return this.normalizeOperation(JSON.parse(escaped));
            } catch (e) {
                console.log('JSON parse failed after escapeLatexForJsonParse:', e.message);
                // Try repairing unescaped ASCII quotes within JSON string values
                const repaired = this.repairJsonStringQuotes(escaped);
                if (repaired !== escaped) {
                    try {
                        return this.normalizeOperation(JSON.parse(repaired));
                    } catch (e2) {
                        console.log('JSON parse failed after repair:', e2.message);
                    }
                }
            }
        }

        // Fallback: try to extract text content from the failed JSON
        const extracted = this.tryExtractTextFromFailedJson(cleaned);
        if (extracted) {
            return {
                action: 'general',
                params: { text: extracted },
                rawResponse: content
            };
        }

        return {
            action: 'general',
            rawResponse: content,
            params: {}
        };
    }

    extractJsonObject(text) {
        const start = text.indexOf('{');
        if (start < 0) return '';

        let depth = 0;
        let inString = false;
        let escape = false;

        for (let i = start; i < text.length; i++) {
            const ch = text[i];

            if (escape) {
                escape = false;
                continue;
            }

            if (ch === '\\') {
                escape = true;
                continue;
            }

            if (ch === '"') {
                inString = !inString;
                continue;
            }

            if (inString) continue;

            if (ch === '{') depth++;
            if (ch === '}') {
                depth--;
                if (depth === 0) {
                    return text.slice(start, i + 1);
                }
            }
        }

        return '';
    }

    tryExtractTextFromFailedJson(text) {
        const keys = ['"replaceText"', '"insertText"', '"text"'];
        for (const key of keys) {
            const value = this.extractJsonStringValue(text, key);
            if (value !== null) return value;
        }
        return '';
    }

    extractJsonStringValue(text, key) {
        const keyPattern = new RegExp(key + '\\s*:\\s*"', 'g');
        let match;
        while ((match = keyPattern.exec(text)) !== null) {
            const startIndex = match.index + match[0].length;
            let result = '';
            let escape = false;
            for (let i = startIndex; i < text.length; i++) {
                const ch = text[i];
                if (escape) {
                    if (ch === 'n') result += '\n';
                    else if (ch === 't') result += '\t';
                    else if (ch === 'r') result += '\r';
                    else if (ch === 'b') result += '\b';
                    else if (ch === 'f') result += '\f';
                    else result += ch;
                    escape = false;
                    continue;
                }
                if (ch === '\\') { escape = true; continue; }
                if (ch === '"') {
                    // ASCII " inside a JSON string value — check if it's a mid-content
                    // quotation mark vs the actual string terminator. If followed by a
                    // letter, CJK character, or digit (not JSON structural), it's content.
                    const rest = text.slice(i + 1);
                    const nextNonSpaceMatch = rest.match(/^\s*(\S)/);
                    if (nextNonSpaceMatch) {
                        const nextChar = nextNonSpaceMatch[1];
                        if (/[\u4e00-\u9fff\u3400-\u4dbfa-zA-Z0-9\u201c\u2018\u300c]/.test(nextChar)) {
                            result += ch;
                            continue;
                        }
                    }
                    if (result.length > 0) return result;
                    break;
                }
                result += ch;
            }
            if (result.length > 0) return result;
        }
        return null;
    }

    repairJsonStringQuotes(jsonText) {
        let result = '';
        let inString = false;
        let escape = false;

        for (let i = 0; i < jsonText.length; i++) {
            const ch = jsonText[i];

            if (escape) {
                result += ch;
                escape = false;
                continue;
            }

            if (ch === '\\') {
                result += ch;
                escape = true;
                continue;
            }

            if (ch === '"') {
                if (!inString) {
                    inString = true;
                    result += ch;
                    continue;
                }
                // Possible end of string — check if followed by content characters
                const rest = jsonText.slice(i + 1);
                const nextNonSpaceMatch = rest.match(/^\s*(\S)/);
                if (nextNonSpaceMatch) {
                    const nextChar = nextNonSpaceMatch[1];
                    // Followed by letter/CJK/digit = mid-content quote, escape it
                    if (/[\u4e00-\u9fff\u3400-\u4dbfa-zA-Z0-9\u201c\u2018\u300c]/.test(nextChar)) {
                        result += '\\"';
                        continue;
                    }
                }
                inString = false;
                result += ch;
                continue;
            }

            result += ch;
        }

        return result;
    }

    sanitizeModelContent(content) {
        return String(content || '')
            .replace(/<think>[\s\S]*?<\/think>/gi, '')
            .replace(/<\/think>/gi, '')
            .trim();
    }

    escapeLatexForJsonParse(jsonText) {
        const source = String(jsonText || '');
        let result = '';
        const jsonControlChars = new Set(['b', 'f', 'n', 'r', 't']);
        const allJsonEscapes = new Set(['"', '\\', '/', 'b', 'f', 'n', 'r', 't']);

        for (let index = 0; index < source.length; index += 1) {
            const char = source[index];
            if (char !== '\\') {
                result += char;
                continue;
            }

            const previousChar = index > 0 ? source[index - 1] : '';
            const nextChunk = source.slice(index + 1);
            const nextChar = nextChunk[0] || '';
            const afterNextChar = nextChunk[1] || '';

            // Valid JSON escapes: \" \\ \/ \b \f \n \r \t \uXXXX
            const isJsonUnicodeEscape = nextChar === 'u'
                && /^[0-9a-fA-F]{4}/.test(nextChunk.slice(1, 5));
            const isJsonControlEscape = jsonControlChars.has(nextChar);
            const isJsonLiteralEscape = nextChar === '"' || nextChar === '\\' || nextChar === '/';

            // \b, \f, \n, \r, \t followed by a letter is a LaTeX command (e.g. \beta, \frac, \nu, \rho, \tau), not a JSON escape
            const isLatexCommand = isJsonControlEscape && /^[a-zA-Z]$/.test(afterNextChar);

            const startsValidJsonEscape = (isJsonLiteralEscape || isJsonControlEscape || isJsonUnicodeEscape)
                && !isLatexCommand;

            const shouldEscape = previousChar !== '\\' && !startsValidJsonEscape;

            result += shouldEscape ? '\\\\' : '\\';
        }

        return result;
    }

    normalizeOperation(operation) {
        const nextOperation = {
            ...(operation || {}),
            params: { ...((operation && operation.params) || {}) }
        };
        const normalizedAction = String(nextOperation.action || '').trim().toLowerCase();

        if (normalizedAction === 'inserttext' || normalizedAction === 'insert' || normalizedAction === 'insert_text') {
            nextOperation.action = 'general';
        } else if (normalizedAction === 'replacetext' || normalizedAction === 'replace' || normalizedAction === 'replace_text') {
            nextOperation.action = 'modify';
        } else if (normalizedAction === 'inserttable' || normalizedAction === 'insert_table' || normalizedAction === 'table') {
            nextOperation.action = 'insertTable';
        }

        return nextOperation;
    }
}

window.AnthropicAdapter = AnthropicAdapter;
