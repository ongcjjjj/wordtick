class CommandParser {
    static parse(userInput, actionType = 'auto') {
        const input = userInput.trim();

        if (actionType === 'modify' || this.isModifyCommand(input)) {
            return this.parseModifyCommand(input);
        }

        if (actionType === 'format' || this.isFormatCommand(input)) {
            return this.parseFormatCommand(input);
        }

        if (actionType === 'table' || this.isTableCommand(input)) {
            return this.parseTableCommand(input);
        }

        if (actionType === 'general') {
            return {
                action: 'general',
                params: { instruction: input }
            };
        }

        if (this.isTableCommand(input)) {
            return this.parseTableCommand(input);
        }

        if (this.isFormatCommand(input)) {
            return this.parseFormatCommand(input);
        }

        return this.parseModifyCommand(input);
    }

    static canHandleDirectly(userInput, actionType = 'auto', insertionPreference = 'body') {
        const input = userInput.trim();

        if (actionType === 'format' || this.isFormatCommand(input)) {
            return true;
        }

        if (actionType === 'table' || this.isTableCommand(input)) {
            return this.shouldHandleTableDirectly(input, insertionPreference);
        }

        if (actionType === 'modify') {
            return this.hasStructuredModifyCommand(input);
        }

        return this.hasStructuredModifyCommand(input);
    }

    static hasStructuredModifyCommand(input) {
        const patterns = [
            /把.+(?:替换为|替换成|改为|改成).+/,
            /将.+(?:替换为|替换成|改为|改成).+/,
            /replace\s+.+\s+with\s+.+/i,
            /change\s+.+\s+to\s+.+/i,
            /.+\s*→\s*.+/
        ];

        return patterns.some((pattern) => pattern.test(input));
    }

    static isModifyCommand(input) {
        const patterns = [
            /替换|replace|将.*替换|把.*改|修改|更改|改动|change|modify|alter/i,
            /把.*换成|将.*改为|把.*改成/i
        ];
        return patterns.some((p) => p.test(input));
    }

    static isFormatCommand(input) {
        const patterns = [
            /加粗|粗体|bold/i,
            /斜体|italic/i,
            /下划线|underline/i,
            /字体大小|字号|font\s*size/i,
            /字体颜色|颜色|font\s*color|font\s*name/i,
            /对齐|居中|左对齐|右对齐|两端对齐|align/i,
            /行间距|line\s*spacing/i,
            /高亮|highlight/i
        ];
        return patterns.some((p) => p.test(input));
    }

    static isTableCommand(input) {
        const patterns = [
            /表格|table|插入.*表/i,
            /行.*列|rows.*columns/i,
            /创建.*表|生成.*表/i
        ];
        return patterns.some((p) => p.test(input));
    }

    static parseModifyCommand(input) {
        const params = {};
        const selectionReplaceMatch = input.match(/(?:把|将)?(?:选中|选中的|当前|这段)?(?:文字|文本|内容)?(?:修改为|改为|改成|替换为|替换成)\s*["“]?(.+?)["”]?$/);

        if (selectionReplaceMatch && /选中|选中的|当前|这段/.test(input)) {
            return {
                action: 'modify',
                params: {
                    replaceText: selectionReplaceMatch[1].trim()
                }
            };
        }

        const replacePatterns = [
            /将["“]?(.+?)["”]?\s*(?:替换为|替换成|改为|改成)\s*["“]?(.+?)["”]?$/,
            /把["“]?(.+?)["”]?\s*(?:替换为|替换成|改为|改成)\s*["“]?(.+?)["”]?$/,
            /replace\s+"?([^"]*)"?\s+with\s+"?([^"]*)"?/i,
            /change\s+"?([^"]*)"?\s+to\s+"?([^"]*)"?/i
        ];

        for (const pattern of replacePatterns) {
            const match = input.match(pattern);
            if (match) {
                params.findText = match[1].trim();
                params.replaceText = match[2].trim();
                break;
            }
        }

        if (!params.findText) {
            const simpleReplaceMatch = input.match(/(.+?)\s*→\s*(.+)/);
            if (simpleReplaceMatch) {
                params.findText = simpleReplaceMatch[1].trim();
                params.replaceText = simpleReplaceMatch[2].trim();
            }
        }

        if (!params.findText) {
            if (selectionReplaceMatch) {
                params.replaceText = selectionReplaceMatch[1].trim();
            } else {
                params.instruction = input;
            }
        }

        return {
            action: 'modify',
            params
        };
    }

    static parseFormatCommand(input) {
        const params = {};

        if (/加粗|粗体|bold/i.test(input)) {
            params.bold = true;
        }

        if (/斜体|italic/i.test(input)) {
            params.italic = true;
        }

        if (/下划线|underline/i.test(input)) {
            params.underline = true;
        }

        const sizeMatch = input.match(/(\d+)\s*(?:号|磅|pt)/i);
        if (sizeMatch) {
            params.fontSize = parseInt(sizeMatch[1], 10);
        }

        const colorMatch = input.match(/#?([0-9a-fA-F]{6})/);
        if (colorMatch) {
            params.fontColor = `#${colorMatch[1]}`;
        } else {
            const colorMap = {
                '红色': '#FF0000',
                '蓝色': '#2563EB',
                '绿色': '#16A34A',
                '黑色': '#111111',
                '灰色': '#6B7280',
                '黄色': '#EAB308'
            };

            Object.entries(colorMap).forEach(([name, value]) => {
                if (input.includes(name)) {
                    params.fontColor = value;
                }
            });
        }

        if (/居中|center/i.test(input)) {
            params.alignment = 'center';
        } else if (/左对齐|left/i.test(input)) {
            params.alignment = 'left';
        } else if (/右对齐|right/i.test(input)) {
            params.alignment = 'right';
        } else if (/两端对齐|justify/i.test(input)) {
            params.alignment = 'justify';
        }

        const fontNameMatch = input.match(/字体(?:为|是|:|：)?\s*([^\s,，]+)/);
        if (fontNameMatch) {
            params.fontName = fontNameMatch[1];
        }

        return {
            action: 'format',
            params
        };
    }

    static parseTableCommand(input) {
        const params = { rows: 3, columns: 3, hasHeader: false };

        const dimensionsMatch = input.match(/(\d+)\s*(?:行\s*)?([xX×✕✖]\uFE0F?)\s*(\d+)\s*列?/);
        if (dimensionsMatch) {
            params.rows = parseInt(dimensionsMatch[1], 10);
            params.columns = parseInt(dimensionsMatch[3], 10);
        } else {
            const rowColMatch = input.match(/(\d+)\s*行\s*(\d+)\s*列/);
            if (rowColMatch) {
                params.rows = parseInt(rowColMatch[1], 10);
                params.columns = parseInt(rowColMatch[2], 10);
            } else {
                const rowsMatch = input.match(/(\d+)\s*[行航]/);
                if (rowsMatch) {
                    params.rows = parseInt(rowsMatch[1], 10);
                }

                const colsMatch = input.match(/(\d+)\s*[列栏]/);
                if (colsMatch) {
                    params.columns = parseInt(colsMatch[1], 10);
                }
            }
        }

        if (/无表头|不带表头|没有表头|without\s+headers?|no\s+headers?/i.test(input)) {
            params.hasHeader = false;
        } else if (/(带表头|包含表头|需要表头|有表头|with\s+headers?)/i.test(input)) {
            params.hasHeader = true;
        }

        return {
            action: 'insertTable',
            params
        };
    }

    static shouldHandleTableDirectly(input, insertionPreference = 'body') {
        if (insertionPreference !== 'body') {
            return false;
        }

        return this.isExplicitEmptyTableCommand(input);
    }

    static isExplicitEmptyTableCommand(input) {
        return /空表格|空白表格|空表|blank\s+table|empty\s+table|不要内容|无需内容|不填内容|不需要内容|留空/.test(input);
    }
}

window.CommandParser = CommandParser;
