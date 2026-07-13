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
            /行间距|行距|段前|段后|首行缩进|悬挂缩进|line\s*spacing/i,
            /高亮|highlight/i,
            /大标题|主标题|一级标题|二级标题|三级标题|四级标题|五级标题|六级标题|heading\s*[1-6]|title\s*style/i,
            /插入目录|生成目录|自动目录|更新目录|table\s+of\s+contents|\btoc\b/i,
            /多级编号|多级列表|项目符号|编号列表|有序列表|无序列表|[一二三四五六1-6]级编号|numbered\s+list|bulleted\s+list/i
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
        if (/目录|table\s+of\s+contents|\bTOC\b/i.test(input)) {
            const levelMatch = input.match(/(?:到|显示到|包含到|截至)\s*(?:第)?([一二三四五六1-6])级|([1-6])\s*级/i);
            const levelMap = { 一: 1, 二: 2, 三: 3, 四: 4, 五: 5, 六: 6 };
            const rawLevel = levelMatch && (levelMatch[1] || levelMatch[2]);
            return {
                action: 'insertToc',
                params: {
                    maxLevel: rawLevel ? (levelMap[rawLevel] || parseInt(rawLevel, 10)) : 3,
                    title: /不要标题|无标题|without\s+title/i.test(input) ? '' : '目录'
                }
            };
        }

        if (/多级编号|多级列表|(?:第)?[一二三四五六1-6]级编号|项目符号|编号列表|有序列表|无序列表|multilevel\s+list|numbered\s+list|bullet(?:ed)?\s+list/i.test(input)) {
            const levelMatch = input.match(/(?:第)?([一二三四五六1-6])级/);
            const levelMap = { 一: 1, 二: 2, 三: 3, 四: 4, 五: 5, 六: 6 };
            const rawLevel = levelMatch && levelMatch[1];
            return {
                action: 'applyList',
                params: {
                    listType: /项目符号|无序|bullet/i.test(input) ? 'bulleted' : 'numbered',
                    level: rawLevel ? (levelMap[rawLevel] || parseInt(rawLevel, 10)) : 1,
                    multilevel: /多级编号|多级列表|(?:第)?[一二三四五六1-6]级编号|multilevel\s+list/i.test(input)
                }
            };
        }

        const params = {};

        const headingMatch = input.match(/(?:设为|设置为|改为|应用)?\s*(文档大标题|大标题|主标题|标题\s*[1-6一二三四五六]级|[一二三四五六1-6]级标题|heading\s*[1-6]|title)/i);
        if (headingMatch) {
            const headingText = headingMatch[1];
            const levelMap = { 一: 1, 二: 2, 三: 3, 四: 4, 五: 5, 六: 6 };
            const levelMatch = headingText.match(/([一二三四五六1-6])/);
            if (/文档大标题|大标题|主标题|^title$/i.test(headingText)) {
                params.style = 'title';
            } else if (levelMatch) {
                params.headingLevel = levelMap[levelMatch[1]] || parseInt(levelMatch[1], 10);
            }
        } else if (/正文样式|设为正文|设置为正文|normal\s+style/i.test(input)) {
            params.style = 'normal';
        }

        if (/加粗|粗体|bold/i.test(input)) {
            params.bold = true;
        }

        if (/斜体|italic/i.test(input)) {
            params.italic = true;
        }

        if (/下划线|underline/i.test(input)) {
            params.underline = true;
        }

        const lineSpacingMatch = input.match(/(\d+(?:\.\d+)?)\s*倍(?:行距|行间距)/);
        const fixedLineSpacingMatch = input.match(/(?:固定值|行距|行间距)(?:为|是|:|：)?\s*(\d+(?:\.\d+)?)\s*(?:磅|pt)/i);
        const spaceBeforeMatch = input.match(/段前(?:为|是|:|：)?\s*(\d+(?:\.\d+)?)\s*(?:磅|pt)/i);
        const spaceAfterMatch = input.match(/段后(?:为|是|:|：)?\s*(\d+(?:\.\d+)?)\s*(?:磅|pt)/i);
        const leftIndentMatch = input.match(/左缩进(?:为|是|:|：)?\s*(\d+(?:\.\d+)?)\s*(?:磅|pt)/i);
        const rightIndentMatch = input.match(/右缩进(?:为|是|:|：)?\s*(\d+(?:\.\d+)?)\s*(?:磅|pt)/i);

        const chineseSizeMap = {
            初号: 42, 小初: 36, 一号: 26, 小一: 24,
            二号: 22, 小二: 18, 三号: 16, 小三: 15,
            四号: 14, 小四: 12, 五号: 10.5, 小五: 9,
            六号: 7.5, 小六: 6.5, 七号: 5.5, 八号: 5
        };
        const chineseSizeMatch = input.match(/(小初|初号|小一|一号|小二|二号|小三|三号|小四|四号|小五|五号|小六|六号|七号|八号)/);
        const pointSizeMatch = input.match(/(\d+(?:\.\d+)?)\s*(?:磅|pt)/i);
        const pointValueUsedByParagraphFormat = fixedLineSpacingMatch || spaceBeforeMatch || spaceAfterMatch || leftIndentMatch || rightIndentMatch;
        if (chineseSizeMatch) {
            params.fontSize = chineseSizeMap[chineseSizeMatch[1]];
        } else if (pointSizeMatch && !pointValueUsedByParagraphFormat) {
            params.fontSize = parseFloat(pointSizeMatch[1]);
        }

        if (lineSpacingMatch) {
            params.lineSpacingMultiplier = parseFloat(lineSpacingMatch[1]);
        } else if (fixedLineSpacingMatch) {
            params.lineSpacing = parseFloat(fixedLineSpacingMatch[1]);
        }

        if (spaceBeforeMatch) params.spaceBefore = parseFloat(spaceBeforeMatch[1]);
        if (spaceAfterMatch) params.spaceAfter = parseFloat(spaceAfterMatch[1]);

        const firstLineMatch = input.match(/首行缩进(?:为|是|:|：)?\s*(\d+(?:\.\d+)?)\s*(?:字符|字)/);
        if (firstLineMatch) params.firstLineIndent = parseFloat(firstLineMatch[1]) * 12;
        if (leftIndentMatch) params.leftIndent = parseFloat(leftIndentMatch[1]);
        if (rightIndentMatch) params.rightIndent = parseFloat(rightIndentMatch[1]);

        if (/段前分页|另起一页|page\s*break\s*before/i.test(input)) params.pageBreakBefore = true;
        if (/与下段同页|与下段保持|keep\s*with\s*next/i.test(input)) params.keepWithNext = true;
        if (/段中不分页|段落不跨页|keep\s*lines\s*together/i.test(input)) params.keepTogether = true;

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
