class DocumentUtils {
    static async getSelectionInfo() {
        return Word.run(async (context) => {
            const selection = context.document.getSelection();
            selection.load('text');
            await context.sync();

            const text = selection.text;
            return {
                text,
                length: text.length,
                isEmpty: text.length === 0
            };
        });
    }

    static async getSelectionOoxml() {
        return Word.run(async (context) => {
            const selection = context.document.getSelection();
            const ooxmlResult = selection.getOoxml();
            await context.sync();
            return ooxmlResult.value;
        });
    }

    static hasMathContentInOoxml(ooxml) {
        return /<m:oMath[\s>/]/.test(ooxml || '');
    }

    static async replaceText(findText, replaceText, options = {}) {
        return Word.run(async (context) => {
            const normalizedReplacement = this.normalizeText(replaceText);

            if (findText) {
                const searchResults = context.document.body.search(findText, {
                    matchCase: false,
                    matchWholeWord: false
                });
                searchResults.load('items');
                await context.sync();

                if (!searchResults.items.length) {
                    return { success: false, error: `未找到文本：${findText}` };
                }

                const targets = options.replaceAll ? searchResults.items : searchResults.items.slice(0, 1);
                if (!options.ommlFormulaEnabled) {
                    targets.forEach((result) => {
                        result.insertText(normalizedReplacement, Word.InsertLocation.replace);
                    });
                    await context.sync();
                    return { success: true, count: targets.length };
                }

                const ooxmlResults = targets.map((result) => result.getOoxml());
                await context.sync();

                let changedCount = 0;
                targets.forEach((result, index) => {
                    const sourceOoxml = ooxmlResults[index].value || '';
                    const patched = this.replaceVisibleTextInOoxml(sourceOoxml, findText, normalizedReplacement);
                    if (patched.changed) {
                        result.insertOoxml(patched.ooxml, Word.InsertLocation.replace);
                        changedCount += 1;
                    }
                });

                if (!changedCount) {
                    return { success: false, error: `未修改文本：匹配内容位于受保护的 OMML 公式中：${findText}` };
                }

                await context.sync();
                return {
                    success: true,
                    count: changedCount,
                    skippedFormulaMatches: targets.length - changedCount
                };
            }

            const selection = context.document.getSelection();
            if (options.ommlFormulaEnabled) {
                const selectionOoxmlResult = selection.getOoxml();
                await context.sync();
                if (this.hasMathContentInOoxml(selectionOoxmlResult.value)) {
                    return {
                        success: false,
                        error: '已取消替换：当前选区包含受保护的 OMML 公式，请缩小到纯文本范围后重试。'
                    };
                }
                selection.insertOoxml(this.buildContentOoxml(normalizedReplacement), Word.InsertLocation.replace);
            } else {
                selection.insertText(normalizedReplacement, Word.InsertLocation.replace);
            }
            await context.sync();
            return { success: true, count: 1, inserted: true };
        });
    }

    static async applyDataCorrections(corrections = []) {
        const normalizedCorrections = this.normalizeDataCorrections(corrections);
        if (!normalizedCorrections.length) {
            return {
                success: false,
                error: 'AI 未返回可执行的数据修正项，未修改文档；请确认选区包含需要校核的数字或缩小选区后重试',
                noCorrections: true
            };
        }

        return Word.run(async (context) => {
            const selection = context.document.getSelection();
            let changedCount = 0;
            const missing = [];

            for (const correction of normalizedCorrections) {
                // 优先用 AI 返回的 context 定位：先搜含目标数字的原文片段，
                // 在其内部替换目标数字，避免同值多处误改或短数字命中长数字子串。
                let targetRange = await this.locateCorrectionRange(context, selection, correction);

                if (!targetRange) {
                    missing.push(correction.findText);
                    continue;
                }

                const targetOoxmlResult = targetRange.getOoxml();
                await context.sync();
                if (this.hasMathContentInOoxml(targetOoxmlResult.value)) {
                    missing.push(correction.findText);
                    continue;
                }

                targetRange.insertText(correction.replaceText, Word.InsertLocation.replace);
                changedCount += 1;
            }

            await context.sync();
            if (changedCount === 0 && missing.length) {
                const ooxmlResult = selection.getOoxml();
                await context.sync();
                const patchedOoxml = this.applyDataCorrectionsToOoxml(ooxmlResult.value, normalizedCorrections);

                if (patchedOoxml.changedCount > 0) {
                    selection.insertOoxml(patchedOoxml.ooxml, Word.InsertLocation.replace);
                    await context.sync();
                    return {
                        success: true,
                        count: patchedOoxml.changedCount,
                        usedOoxmlPatch: true,
                        missing: patchedOoxml.missing
                    };
                }

                return {
                    success: false,
                    error: `未能在当前选区找到待替换数据：${missing.slice(0, 5).join('、')}${missing.length > 5 ? ' 等' : ''}`
                };
            }

            return {
                success: true,
                count: changedCount,
                missing
            };
        });
    }

    // 用 AI 返回的 context（含目标数字的一小段原文）把替换范围唯一化。
    // 先在选区里搜 context，命中后仅在该片段内查目标数字再替换；
    // AI 未给 context 时退回旧的裸数字全字搜索，保持向后兼容。
    static async locateCorrectionRange(context, selection, correction) {
        const { findText, context: snippet } = correction;

        if (snippet && snippet.includes(findText) && snippet !== findText) {
            const snippetResults = selection.search(snippet, {
                matchCase: true,
                ignorePunct: false
            });
            snippetResults.load('items');
            await context.sync();

            if (snippetResults.items.length) {
                const host = snippetResults.items[0];
                const inner = host.search(findText, { matchCase: true });
                inner.load('items');
                await context.sync();

                if (inner.items.length) {
                    return inner.items[0];
                }
            }
        }

        // 回退：直接搜目标数字。用全字匹配避免短数字命中长数字子串（如 3.3 命中 833.33）。
        const directResults = selection.search(findText, {
            matchCase: true,
            matchWholeWord: true
        });
        directResults.load('items');
        await context.sync();

        if (directResults.items.length === 1) {
            return directResults.items[0];
        }

        // 多处同值且无 context 可区分：不猜，交给 OOXML 兜底或报 missing。
        return null;
    }

    static applyDataCorrectionsToOoxml(ooxml, corrections = []) {
        let nextOoxml = String(ooxml || '');
        const missing = [];
        let changedCount = 0;

        corrections.forEach((correction) => {
            const patched = this.replaceVisibleTextInOoxml(
                nextOoxml,
                correction.findText,
                correction.replaceText
            );

            if (patched.changed) {
                nextOoxml = patched.ooxml;
                changedCount += 1;
            } else {
                missing.push(correction.findText);
            }
        });

        return {
            ooxml: nextOoxml,
            changedCount,
            missing
        };
    }

    static replaceVisibleTextInOoxml(ooxml, findText, replaceText) {
        const source = String(ooxml || '');
        const needle = String(findText || '');
        const replacement = String(replaceText || '');
        if (!source || !needle || !replacement) {
            return { ooxml: source, changed: false };
        }

        const mathRanges = [];
        const mathPattern = /<m:oMathPara\b[\s\S]*?<\/m:oMathPara>|<m:oMath\b[\s\S]*?<\/m:oMath>/gi;
        let mathMatch = mathPattern.exec(source);
        while (mathMatch) {
            mathRanges.push({
                start: mathMatch.index,
                end: mathMatch.index + mathMatch[0].length
            });
            mathMatch = mathPattern.exec(source);
        }

        const textNodePattern = /<(w:t)([^>]*)>([\s\S]*?)<\/\1>/g;
        const nodes = [];
        let visibleText = '';
        let previousNodeEnd = 0;
        let match = textNodePattern.exec(source);

        while (match) {
            const nodeStart = match.index;
            const nodeEnd = match.index + match[0].length;
            const isInsideMath = mathRanges.some((range) =>
                nodeStart >= range.start && nodeEnd <= range.end
            );

            if (!isInsideMath) {
                const crossesMath = mathRanges.some((range) =>
                    range.start >= previousNodeEnd && range.end <= nodeStart
                );
                if (crossesMath) {
                    visibleText += '\u0000';
                }

                const decodedText = this.decodeXmlText(match[3]);
                nodes.push({
                    start: nodeStart,
                    end: nodeEnd,
                    tag: match[1],
                    attributes: match[2] || '',
                    rawText: match[3],
                    text: decodedText,
                    textStart: visibleText.length,
                    textEnd: visibleText.length + decodedText.length
                });
                visibleText += decodedText;
                previousNodeEnd = nodeEnd;
            }

            match = textNodePattern.exec(source);
        }

        const normalizedVisibleText = visibleText.replace(/\u00a0/g, ' ');
        const normalizedNeedle = needle.replace(/\u00a0/g, ' ');
        const visibleIndex = normalizedVisibleText.indexOf(normalizedNeedle);
        if (visibleIndex < 0) {
            return { ooxml: source, changed: false };
        }

        const visibleEnd = visibleIndex + normalizedNeedle.length;
        const affectedNodes = nodes.filter((node) =>
            node.textEnd > visibleIndex && node.textStart < visibleEnd
        );

        if (!affectedNodes.length) {
            return { ooxml: source, changed: false };
        }

        const firstNode = affectedNodes[0];
        const lastNode = affectedNodes[affectedNodes.length - 1];
        const prefixLength = Math.max(0, visibleIndex - firstNode.textStart);
        const suffixStart = Math.max(0, visibleEnd - lastNode.textStart);
        const prefix = firstNode.text.slice(0, prefixLength);
        const suffix = lastNode.text.slice(suffixStart);
        const mergedText = `${prefix}${replacement}${suffix}`;
        const replacementNodeXml = `<${firstNode.tag}${firstNode.attributes}>${this.escapeXmlText(mergedText)}</${firstNode.tag}>`;

        return {
            ooxml: `${source.slice(0, firstNode.start)}${replacementNodeXml}${source.slice(lastNode.end)}`,
            changed: true
        };
    }

    static decodeXmlText(value) {
        return String(value || '')
            .replace(/&lt;/g, '<')
            .replace(/&gt;/g, '>')
            .replace(/&quot;/g, '"')
            .replace(/&apos;/g, "'")
            .replace(/&amp;/g, '&');
    }

    static normalizeDataCorrections(corrections = []) {
        if (!Array.isArray(corrections)) {
            return [];
        }

        const seen = new Set();
        return corrections
            .map((correction) => {
                const findText = this.normalizeText(correction.findText || correction.oldText || correction.from);
                const replaceText = this.normalizeText(correction.replaceText || correction.newText || correction.to);
                const context = this.normalizeText(correction.context || correction.snippet || correction.sentence);
                return { findText, replaceText, context };
            })
            .filter((correction) => {
                if (!correction.findText || !correction.replaceText || correction.findText === correction.replaceText) {
                    return false;
                }

                if (this.isUnitOnlyDataCorrection(correction.findText, correction.replaceText)) {
                    return false;
                }

                const key = `${correction.findText}\u0000${correction.replaceText}`;
                if (seen.has(key)) {
                    return false;
                }

                seen.add(key);
                return true;
            });
    }

    static isUnitOnlyDataCorrection(findText, replaceText) {
        return this.isUnitLikeCorrectionText(findText) && this.isUnitLikeCorrectionText(replaceText);
    }

    static isUnitLikeCorrectionText(value) {
        const text = this.normalizeText(value);
        if (!text) {
            return false;
        }

        if (/\d+\.\d+/.test(text) || /[=≈≃≅≡<>≤≥]/.test(text)) {
            return false;
        }

        const compact = text
            .replace(/[\s{}()[\]^_.,;:·•*/\\+\-]+/g, '')
            .replace(/\d+/g, '');

        return /[A-Za-z%‰°℃℉μµΩ\u{1D400}-\u{1D7FF}]/u.test(compact)
            && /^[A-Za-z%‰°℃℉μµΩ\u{1D400}-\u{1D7FF}]+$/u.test(compact);
    }

    static async applyFormat(formatParams = {}) {
        return Word.run(async (context) => {
            const selection = context.document.getSelection();
            const paragraphs = selection.paragraphs;
            const originalOoxmlResult = selection.getOoxml();
            paragraphs.load('items');
            selection.font.load('size');
            await context.sync();

            const originalOoxml = originalOoxmlResult.value || '';
            const originalMath = this.extractOmmlFormulas(originalOoxml);
            const hasMath = originalMath.length > 0;
            const hasTable = /<w:tbl[\s>]/i.test(originalOoxml);
            const originalTableStructure = hasTable ? this.getTableStructureSignature(originalOoxml) : '';
            const styleBuiltIn = this.resolveParagraphStyle(formatParams.style || formatParams.paragraphStyle, formatParams.headingLevel);

            if (styleBuiltIn) {
                paragraphs.items.forEach((paragraph) => {
                    paragraph.styleBuiltIn = styleBuiltIn;
                });
            }

            const alignment = this.resolveAlignment(formatParams.alignment);
            const requestedFontSize = Number(formatParams.fontSize);
            const selectedFontSize = Number(selection.font.size);
            const baseFontSize = Number.isFinite(requestedFontSize) && requestedFontSize > 0
                ? requestedFontSize
                : Number.isFinite(selectedFontSize) && selectedFontSize > 0
                    ? selectedFontSize
                    : 12;
            const lineSpacingMultiplier = Number(formatParams.lineSpacingMultiplier);
            const resolvedLineSpacing = Number.isFinite(lineSpacingMultiplier) && lineSpacingMultiplier > 0
                ? baseFontSize * lineSpacingMultiplier
                : Number(formatParams.lineSpacing);

            paragraphs.items.forEach((paragraph) => {
                if (alignment) paragraph.alignment = alignment;
                if (Number.isFinite(resolvedLineSpacing) && resolvedLineSpacing > 0) paragraph.lineSpacing = resolvedLineSpacing;
                if (formatParams.spaceBefore !== undefined) paragraph.spaceBefore = Number(formatParams.spaceBefore);
                if (formatParams.spaceAfter !== undefined) paragraph.spaceAfter = Number(formatParams.spaceAfter);
                if (formatParams.firstLineIndent !== undefined) paragraph.firstLineIndent = Number(formatParams.firstLineIndent);
                if (formatParams.leftIndent !== undefined) paragraph.leftIndent = Number(formatParams.leftIndent);
                if (formatParams.rightIndent !== undefined) paragraph.rightIndent = Number(formatParams.rightIndent);
                if (formatParams.keepWithNext !== undefined) paragraph.keepWithNext = Boolean(formatParams.keepWithNext);
                if (formatParams.keepLinesTogether !== undefined) paragraph.keepLinesTogether = Boolean(formatParams.keepLinesTogether);
                if (formatParams.pageBreakBefore !== undefined) paragraph.pageBreakBefore = Boolean(formatParams.pageBreakBefore);
            });

            let formattedTextRanges = 0;
            let skippedFormulaRanges = 0;

            if (!hasMath) {
                this.applyCharacterFormatToRange(selection, formatParams);
            }

            await context.sync();

            if (hasMath) {
                const paragraphFormattedOoxmlResult = selection.getOoxml();
                await context.sync();
                const paragraphFormattedOoxml = paragraphFormattedOoxmlResult.value || '';
                const paragraphFormattedMath = this.extractOmmlFormulas(paragraphFormattedOoxml);

                if (!this.areOmmlFormulasIdentical(originalMath, paragraphFormattedMath)) {
                    if (!hasTable) {
                        selection.insertOoxml(originalOoxml, Word.InsertLocation.replace);
                        await context.sync();
                    }
                    return {
                        success: false,
                        error: hasTable
                            ? '已停止格式修改：段落格式操作可能改变表格内公式，请立即撤销本次操作。'
                            : '已取消格式修改：检测到段落格式操作改变了选区中的 OMML 公式，原内容已恢复。'
                    };
                }

                const characterResult = await this.applyCharacterFormatToTextRangesOutsideMath(
                    context,
                    selection,
                    paragraphFormattedOoxml,
                    formatParams
                );
                formattedTextRanges = characterResult.formattedTextRanges;
                skippedFormulaRanges = characterResult.skippedFormulaRanges;

                const finalOoxmlResult = selection.getOoxml();
                await context.sync();
                const finalOoxml = finalOoxmlResult.value || '';
                const finalMath = this.extractOmmlFormulas(finalOoxml);
                if (!this.areOmmlFormulasIdentical(originalMath, finalMath)) {
                    if (!hasTable) {
                        selection.insertOoxml(originalOoxml, Word.InsertLocation.replace);
                        await context.sync();
                    }
                    return {
                        success: false,
                        error: hasTable
                            ? '已停止格式修改：检测到表格内公式可能发生变化，请立即撤销本次操作。'
                            : '已取消格式修改：检测到选区中的 OMML 公式可能发生变化，原内容已恢复。'
                    };
                }

                if (hasTable && originalTableStructure !== this.getTableStructureSignature(finalOoxml)) {
                    return {
                        success: false,
                        error: '已停止格式修改：检测到表格结构发生变化，请立即撤销本次操作。'
                    };
                }
            }

            return {
                success: true,
                formattedParagraphs: paragraphs.items.length,
                formattedTextRanges,
                skippedFormulaRanges,
                containsTable: hasTable
            };
        });
    }

    static applyCharacterFormatToRange(range, formatParams = {}) {
        if (formatParams.bold !== undefined) {
            range.font.bold = Boolean(formatParams.bold);
        }
        if (formatParams.italic !== undefined) {
            range.font.italic = Boolean(formatParams.italic);
        }
        if (formatParams.underline !== undefined) {
            range.font.underline = formatParams.underline ? Word.UnderlineType.single : Word.UnderlineType.none;
        }
        if (formatParams.fontSize !== undefined) {
            const fontSize = Number(formatParams.fontSize);
            if (Number.isFinite(fontSize) && fontSize >= 5 && fontSize <= 200) {
                range.font.size = fontSize;
            }
        }
        if (formatParams.fontColor !== undefined) {
            range.font.color = formatParams.fontColor;
        }
        if (formatParams.fontName !== undefined) {
            range.font.name = formatParams.fontName;
        }
        if (formatParams.highlightColor !== undefined) {
            range.font.highlightColor = formatParams.highlightColor;
        }
    }

    static async applyCharacterFormatToTextRangesOutsideMath(context, selection, ooxml, formatParams = {}) {
        if (!this.hasCharacterFormat(formatParams)) {
            return { formattedTextRanges: 0, skippedFormulaRanges: 0 };
        }

        const fragments = this.extractTextFragmentsOutsideMath(ooxml);
        const targets = [];

        fragments.forEach((fragment) => {
            const results = selection.search(fragment, {
                matchCase: true,
                matchWholeWord: false,
                matchWildcards: false
            });
            results.load('items');
            targets.push(results);
        });

        await context.sync();

        const ranges = targets.flatMap((results) => results.items);
        const ooxmlResults = ranges.map((range) => range.getOoxml());
        await context.sync();

        let formattedTextRanges = 0;
        let skippedFormulaRanges = 0;
        ranges.forEach((range, index) => {
            if (this.hasMathContentInOoxml(ooxmlResults[index].value || '')) {
                skippedFormulaRanges += 1;
                return;
            }

            this.applyCharacterFormatToRange(range, formatParams);
            formattedTextRanges += 1;
        });

        if (formattedTextRanges) {
            await context.sync();
        }

        return { formattedTextRanges, skippedFormulaRanges };
    }

    static extractTextFragmentsOutsideMath(ooxml) {
        const source = String(ooxml || '');
        const mathPattern = /<m:oMathPara\b[\s\S]*?<\/m:oMathPara>|<m:oMath\b[\s\S]*?<\/m:oMath>/gi;
        const fragments = [];
        const seen = new Set();
        let offset = 0;
        let match;

        const collect = (xml) => {
            const textPattern = /<w:t\b[^>]*>([\s\S]*?)<\/w:t>/gi;
            let textMatch;
            while ((textMatch = textPattern.exec(xml)) !== null) {
                const text = this.decodeXmlText(textMatch[1]);
                if (!text || !text.trim() || seen.has(text)) {
                    continue;
                }
                seen.add(text);
                fragments.push(text);
            }
        };

        while ((match = mathPattern.exec(source)) !== null) {
            collect(source.slice(offset, match.index));
            offset = match.index + match[0].length;
        }
        collect(source.slice(offset));

        return fragments;
    }

    static getTableStructureSignature(ooxml) {
        const source = String(ooxml || '');
        const tables = source.match(/<w:tbl\b[\s\S]*?<\/w:tbl>/gi) || [];

        return tables.map((table) => {
            const rows = (table.match(/<w:tr\b/gi) || []).length;
            const cells = (table.match(/<w:tc\b/gi) || []).length;
            const grids = (table.match(/<w:gridCol\b/gi) || []).length;
            const merges = (table.match(/<w:(?:gridSpan|vMerge)\b[^>]*\/?\s*>/gi) || [])
                .map((item) => item.replace(/\s+/g, ' ').trim())
                .join('|');
            return `${rows}:${cells}:${grids}:${merges}`;
        }).join('||');
    }

    static applyCharacterFormatOutsideMath(ooxml, formatParams = {}) {
        const source = String(ooxml || '');
        if (!source || !this.hasCharacterFormat(formatParams)) {
            return source;
        }

        const mathPattern = /<m:oMathPara\b[\s\S]*?<\/m:oMathPara>|<m:oMath\b[\s\S]*?<\/m:oMath>/gi;
        let result = '';
        let offset = 0;
        let match;

        while ((match = mathPattern.exec(source)) !== null) {
            result += this.applyCharacterFormatToWordRuns(source.slice(offset, match.index), formatParams);
            result += match[0];
            offset = match.index + match[0].length;
        }

        result += this.applyCharacterFormatToWordRuns(source.slice(offset), formatParams);
        return result;
    }

    static hasCharacterFormat(formatParams = {}) {
        return ['bold', 'italic', 'underline', 'fontSize', 'fontColor', 'fontName', 'highlightColor']
            .some((key) => formatParams[key] !== undefined);
    }

    static applyCharacterFormatToWordRuns(xml, formatParams = {}) {
        return String(xml || '').replace(/<w:r\b([^>]*)>([\s\S]*?)<\/w:r>/gi, (runXml, attributes, content) => {
            const existingProperties = content.match(/^\s*<w:rPr\b[^>]*>[\s\S]*?<\/w:rPr>/i);
            const propertyXml = this.buildRunPropertyXml(
                existingProperties ? existingProperties[0] : '<w:rPr></w:rPr>',
                formatParams
            );
            const nextContent = existingProperties
                ? content.replace(existingProperties[0], propertyXml)
                : `${propertyXml}${content}`;
            return `<w:r${attributes}>${nextContent}</w:r>`;
        });
    }

    static buildRunPropertyXml(existingXml, formatParams = {}) {
        let inner = String(existingXml || '')
            .replace(/^\s*<w:rPr\b[^>]*>/i, '')
            .replace(/<\/w:rPr>\s*$/i, '');

        const setProperty = (pattern, propertyXml) => {
            inner = pattern.test(inner)
                ? inner.replace(pattern, propertyXml)
                : `${inner}${propertyXml}`;
        };

        if (formatParams.bold !== undefined) {
            setProperty(/<w:b\b[^>]*(?:\/>|>[\s\S]*?<\/w:b>)/i, formatParams.bold ? '<w:b/>' : '<w:b w:val="0"/>');
        }
        if (formatParams.italic !== undefined) {
            setProperty(/<w:i\b[^>]*(?:\/>|>[\s\S]*?<\/w:i>)/i, formatParams.italic ? '<w:i/>' : '<w:i w:val="0"/>');
        }
        if (formatParams.underline !== undefined) {
            setProperty(/<w:u\b[^>]*(?:\/>|>[\s\S]*?<\/w:u>)/i, `<w:u w:val="${formatParams.underline ? 'single' : 'none'}"/>`);
        }

        const fontSize = Number(formatParams.fontSize);
        if (Number.isFinite(fontSize) && fontSize >= 5 && fontSize <= 200) {
            const halfPoints = Math.round(fontSize * 2);
            setProperty(/<w:sz\b[^>]*(?:\/>|>[\s\S]*?<\/w:sz>)/i, `<w:sz w:val="${halfPoints}"/>`);
            setProperty(/<w:szCs\b[^>]*(?:\/>|>[\s\S]*?<\/w:szCs>)/i, `<w:szCs w:val="${halfPoints}"/>`);
        }

        if (formatParams.fontColor !== undefined) {
            const color = String(formatParams.fontColor).replace(/^#/, '').toUpperCase();
            if (/^[0-9A-F]{6}$/.test(color)) {
                setProperty(/<w:color\b[^>]*(?:\/>|>[\s\S]*?<\/w:color>)/i, `<w:color w:val="${color}"/>`);
            }
        }

        if (formatParams.fontName !== undefined) {
            const fontName = this.escapeXmlAttribute(formatParams.fontName);
            setProperty(
                /<w:rFonts\b[^>]*(?:\/>|>[\s\S]*?<\/w:rFonts>)/i,
                `<w:rFonts w:ascii="${fontName}" w:hAnsi="${fontName}" w:eastAsia="${fontName}" w:cs="${fontName}"/>`
            );
        }

        if (formatParams.highlightColor !== undefined) {
            const fill = String(formatParams.highlightColor).replace(/^#/, '').toUpperCase();
            if (/^[0-9A-F]{6}$/.test(fill)) {
                setProperty(/<w:shd\b[^>]*(?:\/>|>[\s\S]*?<\/w:shd>)/i, `<w:shd w:val="clear" w:color="auto" w:fill="${fill}"/>`);
            }
        }

        return `<w:rPr>${inner}</w:rPr>`;
    }

    static extractOmmlFormulas(ooxml) {
        const source = String(ooxml || '');
        const formulas = [];
        const pattern = /<m:oMathPara\b[\s\S]*?<\/m:oMathPara>|<m:oMath\b[\s\S]*?<\/m:oMath>/gi;
        let match;

        while ((match = pattern.exec(source)) !== null) {
            formulas.push(match[0].replace(/>\s+</g, '><').trim());
        }

        return formulas;
    }

    static areOmmlFormulasIdentical(before, after) {
        return before.length === after.length && before.every((formula, index) => (
            this.normalizeOmmlFormulaForComparison(formula)
            === this.normalizeOmmlFormulaForComparison(after[index])
        ));
    }

    static normalizeOmmlFormulaForComparison(formula) {
        return String(formula || '')
            .replace(/>\s+</g, '><')
            .replace(/<([\w:.-]+)([^<>]*?)(\/?)>/g, (tag, name, rawAttributes, selfClosing) => {
                const attributes = [];
                const attributePattern = /([\w:.-]+)\s*=\s*("[^"]*"|'[^']*')/g;
                let attributeMatch;

                while ((attributeMatch = attributePattern.exec(rawAttributes)) !== null) {
                    const attributeName = attributeMatch[1];
                    if (/^xmlns(?::|$)/i.test(attributeName)
                        || /^w:rsid/i.test(attributeName)
                        || /^(?:w14|w15):(?:paraId|textId)$/i.test(attributeName)) {
                        continue;
                    }
                    attributes.push(`${attributeName}=${attributeMatch[2]}`);
                }

                attributes.sort();
                return `<${name}${attributes.length ? ` ${attributes.join(' ')}` : ''}${selfClosing ? '/' : ''}>`;
            })
            .trim();
    }

    static resolveParagraphStyle(style, headingLevel) {
        const normalized = String(style || '').trim().toLowerCase().replace(/[\s_-]+/g, '');
        const explicitLevel = Number(headingLevel);
        const headingMatch = normalized.match(/^(?:heading|标题)([1-6])$/);
        const level = Number.isInteger(explicitLevel) && explicitLevel >= 1 && explicitLevel <= 6
            ? explicitLevel
            : headingMatch ? Number(headingMatch[1]) : 0;

        if (level) {
            return this.getHeadingStyleBuiltIn(level);
        }
        if (normalized === 'title' || normalized === '大标题' || normalized === '文档标题') {
            return 'Title';
        }
        if (normalized === 'subtitle' || normalized === '副标题') {
            return 'Subtitle';
        }
        if (normalized === 'normal' || normalized === 'body' || normalized === '正文') {
            return this.getBodyStyleBuiltIn();
        }

        return null;
    }

    static resolveAlignment(alignment) {
        const normalized = String(alignment || '').trim().toLowerCase();
        const alignMap = {
            left: Word.Alignment.left,
            左对齐: Word.Alignment.left,
            center: Word.Alignment.center,
            居中: Word.Alignment.center,
            right: Word.Alignment.right,
            右对齐: Word.Alignment.right,
            justify: Word.Alignment.justify,
            两端对齐: Word.Alignment.justify
        };

        return alignMap[normalized] || null;
    }

    static async insertTable(rows, columns, options = {}, insertionPreference = 'body') {
        return Word.run(async (context) => {
            const selection = context.document.getSelection();
            const normalized = this.normalizeTablePayload(rows, columns, options, insertionPreference);
            const headingParagraph = this.insertHeadingIfNeeded(selection, normalized.headingText, normalized.headingLevel);
            const anchor = headingParagraph || selection;
            const table = anchor.insertTable(
                normalized.rows,
                normalized.columns,
                Word.InsertLocation.after,
                normalized.values
            );

            if (normalized.tableStyleBuiltIn) {
                table.styleBuiltIn = normalized.tableStyleBuiltIn;
            }

            if (typeof normalized.styleBandedRows === 'boolean') {
                table.styleBandedRows = normalized.styleBandedRows;
            }

            if (typeof normalized.styleBandedColumns === 'boolean') {
                table.styleBandedColumns = normalized.styleBandedColumns;
            }

            if (typeof normalized.styleFirstColumn === 'boolean') {
                table.styleFirstColumn = normalized.styleFirstColumn;
            }

            if (typeof normalized.styleLastColumn === 'boolean') {
                table.styleLastColumn = normalized.styleLastColumn;
            }

            if (normalized.hasHeader) {
                table.headerRowCount = 1;
                const headerRow = table.rows.getFirst();
                headerRow.font.bold = true;
            }

            if (normalized.tableBorders) {
                this.applyTableBorders(table, normalized.tableBorders);
            }

            await context.sync();
            return {
                success: true,
                rows: normalized.rows,
                columns: normalized.columns,
                insertedHeading: Boolean(headingParagraph)
            };
        });
    }

    static async insertTableOfContents(params = {}) {
        const maxLevel = Math.min(9, Math.max(1, Number(params.maxLevel || params.levels || 3) || 3));
        const title = this.normalizeText(params.title);
        const replaceSelection = Boolean(params.replaceSelection);

        return Word.run(async (context) => {
            const selection = context.document.getSelection();
            const insertLocation = replaceSelection
                ? Word.InsertLocation.replace
                : Word.InsertLocation.after;
            const paragraphsXml = [];

            if (title) {
                paragraphsXml.push(
                    `<w:p><w:pPr><w:pStyle w:val="Title"/></w:pPr><w:r><w:t xml:space="preserve">${this.escapeXml(title)}</w:t></w:r></w:p>`
                );
            }

            paragraphsXml.push(
                `<w:p><w:r><w:fldChar w:fldCharType="begin"/></w:r>`
                + `<w:r><w:instrText xml:space="preserve"> TOC \\o "1-${maxLevel}" \\h \\z \\u </w:instrText></w:r>`
                + '<w:r><w:fldChar w:fldCharType="separate"/></w:r>'
                + '<w:r><w:t>目录将在 Word 中自动更新</w:t></w:r>'
                + '<w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>'
            );

            selection.insertOoxml(this.buildOoxmlPackage(paragraphsXml.join('')), insertLocation);
            await context.sync();
            return { success: true, maxLevel, insertedTitle: Boolean(title) };
        });
    }

    static async applyListFormat(params = {}) {
        const userLevel = Math.min(9, Math.max(1, Number(params.level || params.listLevel || 1) || 1));
        const requestedLevel = userLevel - 1;
        const listType = String(params.listType || params.type || 'numbered').trim().toLowerCase();

        return Word.run(async (context) => {
            const selection = context.document.getSelection();
            const paragraphs = selection.paragraphs;
            paragraphs.load('items');
            await context.sync();

            if (!paragraphs.items.length) {
                return { success: false, error: '当前选区中没有可设置编号的段落' };
            }

            const firstParagraph = paragraphs.items[0];
            if (typeof firstParagraph.startNewList !== 'function') {
                return { success: false, error: '当前 Word 版本不支持通过加载项创建多级列表' };
            }

            const list = firstParagraph.startNewList();
            list.load('id');
            await context.sync();

            if (typeof list.setLevelNumbering === 'function' && typeof Word.ListNumbering !== 'undefined') {
                const numbering = listType === 'bullet' || listType === 'bulleted' || listType === '项目符号'
                    ? Word.ListNumbering.bullet
                    : Word.ListNumbering.arabic;
                list.setLevelNumbering(requestedLevel, numbering);
            }

            paragraphs.items.slice(1).forEach((paragraph) => {
                if (typeof paragraph.attachToList === 'function') {
                    paragraph.attachToList(list.id, requestedLevel);
                }
            });

            await context.sync();
            return {
                success: true,
                paragraphs: paragraphs.items.length,
                listType,
                level: requestedLevel
            };
        });
    }

    static async executeAction(action, params, selectionInfo, insertionPreference = 'body', ommlFormulaEnabled = false) {
        const normalizedAction = this.normalizeActionName(action, params);

        switch (normalizedAction) {
            case 'dataCheck':
                return this.applyDataCorrections(params.dataCorrections || params.corrections || params.replacements || []);

            case 'modify': {
                if (params.findText && params.replaceText) {
                    return this.replaceText(params.findText, params.replaceText, {
                        replaceAll: params.replaceAll,
                        ommlFormulaEnabled
                    });
                }

                if (params.replaceText || params.text || params.newText) {
                    const nextText = params.replaceText || params.text || params.newText;
                    const shouldInsertHeading = this.shouldInsertHeadingForText(params, selectionInfo, insertionPreference, 'modify');
                    return this.insertTextContent(nextText, {
                        selectionInfo,
                        replaceSelection: !shouldInsertHeading,
                        insertionPreference,
                        ommlFormulaEnabled,
                        headingText: params.headingText,
                        headingLevel: params.headingLevel
                    });
                }

                if (params.insertText) {
                    return this.insertTextContent(params.insertText, {
                        selectionInfo,
                        replaceSelection: false,
                        insertionPreference,
                        ommlFormulaEnabled,
                        headingText: params.headingText,
                        headingLevel: params.headingLevel
                    });
                }

                if (params.instruction) {
                    return this.insertTextContent(params.instruction, {
                        selectionInfo,
                        replaceSelection: Boolean(selectionInfo && !selectionInfo.isEmpty),
                        insertionPreference,
                        ommlFormulaEnabled,
                        headingText: params.headingText,
                        headingLevel: params.headingLevel
                    });
                }

                return { success: false, error: '无效的修改参数' };
            }

            case 'format':
                return this.applyFormat(params);

            case 'insertToc':
                return this.insertTableOfContents(params);

            case 'applyList':
                return this.applyListFormat(params);

            case 'insertTable':
                return this.insertTable(params.rows, params.columns, {
                    hasHeader: params.hasHeader,
                    values: params.values,
                    headingText: params.headingText,
                    headingLevel: params.headingLevel,
                    tableStyleBuiltIn: params.tableStyleBuiltIn,
                    styleBandedRows: params.styleBandedRows,
                    styleBandedColumns: params.styleBandedColumns,
                    styleFirstColumn: params.styleFirstColumn,
                    styleLastColumn: params.styleLastColumn,
                    tableBorders: params.tableBorders
                }, insertionPreference);

            case 'general':
                return this.insertTextContent(params.text || params.insertText, {
                    selectionInfo,
                    replaceSelection: Boolean(params.text && selectionInfo && !selectionInfo.isEmpty),
                    insertionPreference,
                    ommlFormulaEnabled,
                    headingText: params.headingText,
                    headingLevel: params.headingLevel
                });

            default:
                return { success: false, error: `未知的操作类型: ${action}` };
        }
    }

    static normalizeActionName(action, params = {}) {
        const normalized = String(action || '').trim().toLowerCase();

        if (!normalized) {
            return params && (params.insertText || params.text) ? 'general' : 'modify';
        }

        if (normalized === 'inserttext' || normalized === 'insert' || normalized === 'insert_text') {
            return 'general';
        }

        if (normalized === 'replacetext' || normalized === 'replace' || normalized === 'replace_text') {
            return 'modify';
        }

        if (normalized === 'inserttable' || normalized === 'insert_table' || normalized === 'table') {
            return 'insertTable';
        }

        if (normalized === 'inserttoc' || normalized === 'insert_toc' || normalized === 'toc' || normalized === 'tableofcontents') {
            return 'insertToc';
        }

        if (normalized === 'applylist' || normalized === 'apply_list' || normalized === 'list' || normalized === 'multilevellist') {
            return 'applyList';
        }

        if (normalized === 'datacheck' || normalized === 'data_check' || normalized === 'data-check') {
            return 'dataCheck';
        }

        if (normalized === 'modify' || normalized === 'format' || normalized === 'general' || normalized === 'inserttable') {
            return normalized === 'inserttable' ? 'insertTable' : normalized;
        }

        return action;
    }

    static async insertTextContent(text, options = {}) {
        const normalizedText = this.normalizeText(text);
        if (!normalizedText) {
            return { success: false, error: '没有可插入的文本内容' };
        }

        if (options.ommlFormulaEnabled) {
            return this.insertTextContentWithOoxml(normalizedText, options);
        }

        return Word.run(async (context) => {
            const selection = context.document.getSelection();
            const headingLevel = this.resolveHeadingLevel(options.headingLevel, options.insertionPreference);
            const headingText = this.normalizeText(options.headingText);
            const shouldInsertHeading = Boolean(headingText && headingLevel > 0);

            if (shouldInsertHeading) {
                const headingParagraph = this.insertHeadingIfNeeded(selection, headingText, headingLevel);
                const bodyParagraph = headingParagraph.insertParagraph(normalizedText, Word.InsertLocation.after);
                bodyParagraph.styleBuiltIn = this.getBodyStyleBuiltIn();
                await context.sync();
                return { success: true, insertedHeading: true };
            }

            const insertLocation = options.replaceSelection
                ? Word.InsertLocation.replace
                : Word.InsertLocation.after;
            const insertedRange = selection.insertText(normalizedText, insertLocation);
            insertedRange.styleBuiltIn = this.getBodyStyleBuiltIn();
            await context.sync();
            return { success: true, insertedHeading: false };
        });
    }

    static async insertTextContentWithOoxml(text, options = {}) {
        const normalizedText = this.normalizeText(text);
        if (!normalizedText) {
            return { success: false, error: '没有可插入的文本内容' };
        }

        return Word.run(async (context) => {
            const selection = context.document.getSelection();
            const headingLevel = this.resolveHeadingLevel(options.headingLevel, options.insertionPreference);
            const headingText = this.normalizeText(options.headingText);
            const shouldInsertHeading = Boolean(headingText && headingLevel > 0);
            const insertLocation = options.replaceSelection
                ? Word.InsertLocation.replace
                : Word.InsertLocation.after;
            const paragraphXml = [];

            if (shouldInsertHeading) {
                paragraphXml.push(this.buildStyledParagraphXml(headingText, this.getHeadingStyleBuiltIn(headingLevel), false));
            }

            paragraphXml.push(...this.buildBodyParagraphsXml(normalizedText));

            const ooxml = this.buildOoxmlPackage(paragraphXml.join(''));
            selection.insertOoxml(ooxml, insertLocation);
            await context.sync();
            return { success: true, insertedHeading: shouldInsertHeading, usedOoxml: true };
        });
    }

    static async insertFormulaAnnotation(annotationText) {
        const normalizedText = this.normalizeText(annotationText);
        if (!normalizedText) {
            return { success: false, error: '没有可插入的公式注释内容' };
        }

        return Word.run(async (context) => {
            const selection = context.document.getSelection();
            const ooxml = this.buildFormulaAnnotationOoxml(normalizedText);
            selection.insertOoxml(ooxml, Word.InsertLocation.after);
            await context.sync();
            return { success: true, usedOoxml: true };
        });
    }

    static buildFormulaAnnotationOoxml(annotationText) {
        const lines = String(annotationText || '')
            .replace(/\r\n/g, '\n')
            .split('\n')
            .map((line) => line.trim())
            .filter(Boolean);
        const bodyXml = [];
        let firstLine = /^式中[：:]/.test(lines[0] || '') ? lines.shift() : '式中：';
        const firstLineMatch = firstLine.match(/^式中[：:]\s*(.*)$/);
        const inlineFirstAnnotation = firstLineMatch ? firstLineMatch[1].trim() : '';

        firstLine = '式中：';
        if (inlineFirstAnnotation) {
            lines.unshift(inlineFirstAnnotation);
        }

        bodyXml.push(this.buildStyledParagraphXml(firstLine, this.getBodyStyleBuiltIn(), false));

        lines.forEach((line) => {
            bodyXml.push(this.buildFormulaAnnotationLineParagraphXml(line));
        });

        return this.buildOoxmlPackage(bodyXml.join(''));
    }

    static buildFormulaAnnotationLineParagraphXml(line) {
        const normalizedLine = this.normalizeFormulaAnnotationLine(line);
        const mathXml = this.buildInlineMathXml(normalizedLine, {
            allowTopLevelFraction: false
        });
        const mathParagraphXml = [
            '<m:oMathPara>',
            '<m:oMathParaPr><m:jc m:val="left"/></m:oMathParaPr>',
            mathXml,
            '</m:oMathPara>'
        ].join('');
        const paragraphProperties = `<w:pPr><w:pStyle w:val="${this.escapeXmlAttribute(this.getBodyStyleBuiltIn())}"/><w:jc w:val="left"/></w:pPr>`;
        return `<w:p>${paragraphProperties}${mathParagraphXml}</w:p>`;
    }

    static normalizeFormulaAnnotationLine(line) {
        const normalizedLine = String(line || '')
            .replace(/^[\-*•]\s*/, '')
            .replace(/\s*-\s*/g, '-')
            .replace(/\s*，\s*/g, '，')
            .replace(/\s*,\s*/g, '，')
            .trim();

        return this.ensureFormulaAnnotationValuePrefix(normalizedLine);
    }

    static ensureFormulaAnnotationValuePrefix(line) {
        const parts = String(line || '').split('，');
        if (parts.length < 3) {
            return line;
        }

        const valueText = parts.slice(2).join('，').trim();
        if (!valueText || /^取/.test(valueText) || /^待确认$/.test(valueText)) {
            return line;
        }

        return `${parts[0]}，${parts[1]}，取${valueText}`;
    }

    static buildContentOoxml(text) {
        const normalizedText = this.normalizeText(text);
        const paragraphsXml = this.buildBodyParagraphsXml(normalizedText).join('');
        return this.buildOoxmlPackage(paragraphsXml);
    }

    static shouldInsertHeadingForText(params = {}, selectionInfo, insertionPreference = 'body', action = 'general') {
        const headingText = this.normalizeText(params.headingText);
        if (!headingText) {
            return false;
        }

        const normalizedPreference = this.normalizeInsertionPreference(insertionPreference);
        if (normalizedPreference === 'body') {
            return false;
        }

        if (action === 'general') {
            return true;
        }

        if (params.insertText) {
            return true;
        }

        return !selectionInfo || selectionInfo.isEmpty;
    }

    static insertHeadingIfNeeded(anchor, headingText, headingLevel) {
        const normalizedHeading = this.normalizeText(headingText);
        const resolvedLevel = this.resolveHeadingLevel(headingLevel);
        if (!normalizedHeading || resolvedLevel <= 0) {
            return null;
        }

        const headingParagraph = anchor.insertParagraph(normalizedHeading, Word.InsertLocation.after);
        headingParagraph.styleBuiltIn = this.getHeadingStyleBuiltIn(resolvedLevel);
        return headingParagraph;
    }

    static normalizeTablePayload(rows, columns, options = {}, insertionPreference = 'body') {
        const safeRows = Math.max(1, parseInt(rows, 10) || 1);
        const safeColumns = Math.max(1, parseInt(columns, 10) || 1);
        const values = this.buildTableValues(safeRows, safeColumns, options.values);

        return {
            rows: safeRows,
            columns: safeColumns,
            values,
            hasHeader: this.normalizeOptionalBoolean(options.hasHeader) === true,
            headingText: this.normalizeText(options.headingText),
            headingLevel: this.resolveHeadingLevel(options.headingLevel, insertionPreference),
            tableStyleBuiltIn: this.normalizeTableStyleBuiltIn(options.tableStyleBuiltIn),
            styleBandedRows: this.normalizeOptionalBoolean(options.styleBandedRows),
            styleBandedColumns: this.normalizeOptionalBoolean(options.styleBandedColumns),
            styleFirstColumn: this.normalizeOptionalBoolean(options.styleFirstColumn),
            styleLastColumn: this.normalizeOptionalBoolean(options.styleLastColumn),
            tableBorders: this.normalizeTableBorders(options.tableBorders)
        };
    }

    // 把 AI 返回的边框规格清洗成安全值：非法线型降级为 none，粗细裁剪到合理范围。
    // AI 掌握样式意图（三线表、无框、虚线等任意组合），这里只做护栏，不判断“种类”。
    static normalizeTableBorders(borders) {
        if (!borders || typeof borders !== 'object') {
            return null;
        }

        const edges = ['top', 'bottom', 'left', 'right', 'insideH', 'insideV', 'headerRow'];
        const allowedVals = new Set(['single', 'double', 'dashed', 'dotted', 'thick', 'none']);
        const result = {};
        let hasAny = false;

        edges.forEach((edge) => {
            const spec = borders[edge];
            if (!spec || typeof spec !== 'object') {
                return;
            }

            const rawVal = this.normalizeText(spec.val).toLowerCase();
            const val = allowedVals.has(rawVal) ? rawVal : (rawVal ? 'single' : 'none');

            let size = parseInt(spec.size, 10);
            if (!Number.isFinite(size)) {
                size = 4;
            }
            size = Math.min(48, Math.max(2, size));

            const rawColor = this.normalizeText(spec.color).replace(/^#/, '');
            const color = /^[0-9a-fA-F]{6}$/.test(rawColor) ? rawColor.toUpperCase() : '000000';

            result[edge] = { val, size, color };
            hasAny = true;
        });

        return hasAny ? result : null;
    }

    // 把清洗后的边框规格逐条落到 Word 表格上。AI 掌握“哪几条线、多粗、什么线型”，
    // 这里只忠实渲染：先把全部边框清成 none，再按规格开启指定的线。
    static applyTableBorders(table, borders) {
        if (!table || !borders) {
            return;
        }

        // 位置名 -> Word.BorderLocation 值；headerRow 单独处理（表头行下边框）。
        const locationMap = {
            top: 'Top',
            bottom: 'Bottom',
            left: 'Left',
            right: 'Right',
            insideH: 'InsideHorizontal',
            insideV: 'InsideVertical'
        };

        // 先整体清空，保证未被规格覆盖的线都不显示（三线表、无框表的前提）。
        const allLocations = ['Top', 'Bottom', 'Left', 'Right', 'InsideHorizontal', 'InsideVertical'];
        allLocations.forEach((location) => {
            const border = table.getBorder(location);
            border.type = Word.BorderType.none;
        });

        Object.keys(locationMap).forEach((edge) => {
            const spec = borders[edge];
            if (!spec) {
                return;
            }
            this.applySingleBorder(table.getBorder(locationMap[edge]), spec);
        });

        // 表头行的下边框（栏目线）：作用在第一行的下边框。
        // 用 getFirst() 拿代理对象，无需 load/sync；不要读 rows.items（未加载会报错）。
        if (borders.headerRow) {
            const headerRow = table.rows.getFirst();
            if (headerRow && typeof headerRow.getBorder === 'function') {
                this.applySingleBorder(headerRow.getBorder('Bottom'), borders.headerRow);
            }
        }
    }

    static applySingleBorder(border, spec) {
        if (!border || !spec) {
            return;
        }

        if (spec.val === 'none') {
            border.type = Word.BorderType.none;
            return;
        }

        const typeMap = {
            single: 'Single',
            double: 'Double',
            dashed: 'Dashed',
            dotted: 'Dotted',
            thick: 'Thick'
        };
        border.type = Word.BorderType[typeMap[spec.val] ? typeMap[spec.val].charAt(0).toLowerCase() + typeMap[spec.val].slice(1) : 'single']
            || Word.BorderType.single;
        // OOXML 的 size 以 1/8 磅为单位，Word.Border.width 以磅计，做一次换算。
        border.width = Math.max(0.25, spec.size / 8);
        border.color = `#${spec.color}`;
    }

    static buildTableValues(rows, columns, sourceValues) {
        return Array.from({ length: rows }, (_, rowIndex) =>
            Array.from({ length: columns }, (_, columnIndex) => {
                const cellValue = Array.isArray(sourceValues?.[rowIndex])
                    ? sourceValues[rowIndex][columnIndex]
                    : '';
                return cellValue === undefined || cellValue === null
                    ? ''
                    : String(cellValue);
            })
        );
    }

    static normalizeOptionalBoolean(value) {
        if (typeof value === 'boolean') {
            return value;
        }

        if (value === 'true') {
            return true;
        }

        if (value === 'false') {
            return false;
        }

        return undefined;
    }

    static normalizeText(value) {
        return typeof value === 'string' ? value.trim() : '';
    }

    static normalizeTableStyleBuiltIn(value) {
        const styleName = this.normalizeText(value);
        if (!styleName) {
            return '';
        }

        const portableStylePattern = /^(TableGrid|TableGridLight|PlainTable[1-5]|GridTable[1-7](?:Light|Dark|Colorful)?(?:_Accent[1-6])?|ListTable[1-7](?:Light|Dark|Colorful)?(?:_Accent[1-6])?)$/;
        return portableStylePattern.test(styleName) ? styleName : '';
    }

    static normalizeInsertionPreference(value = 'body') {
        return /^heading[1-6]$/.test(value) ? value : 'body';
    }

    static resolveHeadingLevel(explicitLevel, insertionPreference = 'body') {
        const parsedLevel = parseInt(explicitLevel, 10);
        if (parsedLevel >= 1 && parsedLevel <= 6) {
            return parsedLevel;
        }

        const normalizedPreference = this.normalizeInsertionPreference(insertionPreference);
        if (normalizedPreference === 'body') {
            return 0;
        }

        return parseInt(normalizedPreference.replace('heading', ''), 10) || 0;
    }

    static getBodyStyleBuiltIn() {
        return 'Normal';
    }

    static getHeadingStyleBuiltIn(level) {
        return `Heading${level}`;
    }

    static async getDocumentContextData() {
        return Word.run(async (context) => {
            const paragraphs = context.document.body.paragraphs;
            paragraphs.load('items/text,items/styleBuiltIn,items/tableNestingLevel');
            await context.sync();

            const paragraphData = paragraphs.items.map((paragraph, index) => ({
                index,
                text: (paragraph.text || '').trim(),
                styleBuiltIn: paragraph.styleBuiltIn || '',
                tableNestingLevel: paragraph.tableNestingLevel || 0
            }));

            const visibleParagraphs = paragraphData.filter((paragraph) => paragraph.text);
            const headings = visibleParagraphs
                .map((paragraph) => ({
                    ...paragraph,
                    level: this.parseHeadingLevel(paragraph.styleBuiltIn)
                }))
                .filter((paragraph) => paragraph.level > 0 && paragraph.tableNestingLevel === 0);

            const sections = headings.map((heading, headingIndex) => {
                const nextBoundary = headings
                    .slice(headingIndex + 1)
                    .find((candidate) => candidate.level <= heading.level);
                const endIndex = nextBoundary ? nextBoundary.index : paragraphData.length;
                const sectionParagraphs = paragraphData
                    .slice(heading.index, endIndex)
                    .filter((paragraph) => paragraph.text);

                return {
                    id: `heading_${heading.index}_${heading.level}`,
                    title: heading.text,
                    level: heading.level,
                    text: sectionParagraphs.map((paragraph) => paragraph.text).join('\n\n'),
                    paragraphCount: sectionParagraphs.length
                };
            });

            return {
                fullText: visibleParagraphs.map((paragraph) => paragraph.text).join('\n\n'),
                sections
            };
        });
    }

    static async getSelectionReferenceContext(previousParagraphCount = 8, nextParagraphCount = 2) {
        return Word.run(async (context) => {
            const body = context.document.body;
            const bodyParagraphs = body.paragraphs;
            const selection = context.document.getSelection();
            const selectionParagraphs = selection.paragraphs;

            body.load('text');
            bodyParagraphs.load('items/text');
            selection.load('text');
            selectionParagraphs.load('items/text');
            await context.sync();

            const selectionText = this.normalizeReferenceText(selection.text);
            const bodyParagraphTexts = bodyParagraphs.items.map((paragraph) => this.normalizeReferenceText(paragraph.text));
            const selectionParagraphTexts = selectionParagraphs.items
                .map((paragraph) => this.normalizeReferenceText(paragraph.text))
                .filter(Boolean);

            const matchedRange = this.findSelectionParagraphRange(
                bodyParagraphTexts,
                selectionParagraphTexts,
                selectionText
            );

            if (matchedRange) {
                const previousText = bodyParagraphTexts
                    .slice(Math.max(0, matchedRange.start - previousParagraphCount), matchedRange.start)
                    .filter(Boolean)
                    .join('\n\n');
                const nextText = bodyParagraphTexts
                    .slice(matchedRange.end + 1, matchedRange.end + 1 + nextParagraphCount)
                    .filter(Boolean)
                    .join('\n\n');

                return {
                    selectionText,
                    previousText,
                    nextText,
                    matched: true
                };
            }

            const fallbackContext = this.buildSelectionReferenceFallback(
                body.text,
                selection.text,
                previousParagraphCount,
                nextParagraphCount
            );

            return {
                selectionText,
                previousText: fallbackContext.previousText,
                nextText: fallbackContext.nextText,
                matched: false
            };
        });
    }

    static parseHeadingLevel(styleBuiltIn = '') {
        const match = String(styleBuiltIn).match(/^Heading\s*([1-9])$/i);
        return match ? parseInt(match[1], 10) : 0;
    }

    static findSelectionParagraphRange(bodyParagraphTexts, selectionParagraphTexts, selectionText) {
        const normalizedBody = Array.isArray(bodyParagraphTexts) ? bodyParagraphTexts : [];
        const normalizedSelectionParagraphs = Array.isArray(selectionParagraphTexts)
            ? selectionParagraphTexts.filter(Boolean)
            : [];

        if (normalizedSelectionParagraphs.length) {
            const lastStartIndex = normalizedBody.length - normalizedSelectionParagraphs.length;
            for (let startIndex = 0; startIndex <= lastStartIndex; startIndex += 1) {
                const matches = normalizedSelectionParagraphs.every((selectionParagraph, offset) =>
                    this.paragraphsLookRelated(normalizedBody[startIndex + offset], selectionParagraph)
                );

                if (matches) {
                    return {
                        start: startIndex,
                        end: startIndex + normalizedSelectionParagraphs.length - 1
                    };
                }
            }
        }

        if (selectionText) {
            const bodyIndex = normalizedBody.findIndex((paragraph) => paragraph && paragraph.includes(selectionText));
            if (bodyIndex >= 0) {
                return { start: bodyIndex, end: bodyIndex };
            }
        }

        if (normalizedSelectionParagraphs.length) {
            const firstParagraph = normalizedSelectionParagraphs[0];
            const bodyIndex = normalizedBody.findIndex((paragraph) =>
                this.paragraphsLookRelated(paragraph, firstParagraph)
            );
            if (bodyIndex >= 0) {
                return {
                    start: bodyIndex,
                    end: Math.min(normalizedBody.length - 1, bodyIndex + normalizedSelectionParagraphs.length - 1)
                };
            }
        }

        return null;
    }

    static paragraphsLookRelated(bodyParagraph, selectionParagraph) {
        const left = this.normalizeReferenceText(bodyParagraph);
        const right = this.normalizeReferenceText(selectionParagraph);
        if (!left || !right) {
            return false;
        }

        return left === right || left.includes(right) || right.includes(left);
    }

    static buildSelectionReferenceFallback(bodyText, selectionText, previousParagraphCount = 8, nextParagraphCount = 2) {
        const normalizedBodyText = String(bodyText || '').replace(/\r\n/g, '\n');
        const normalizedSelectionText = String(selectionText || '').trim();
        if (!normalizedBodyText || !normalizedSelectionText) {
            return { previousText: '', nextText: '' };
        }

        const selectionIndex = normalizedBodyText.indexOf(normalizedSelectionText);
        if (selectionIndex < 0) {
            return { previousText: '', nextText: '' };
        }

        const beforeText = normalizedBodyText.slice(0, selectionIndex);
        const afterText = normalizedBodyText.slice(selectionIndex + normalizedSelectionText.length);
        const previousLines = beforeText
            .split(/\n+/)
            .map((line) => this.normalizeReferenceText(line))
            .filter(Boolean)
            .slice(-previousParagraphCount);
        const nextLines = afterText
            .split(/\n+/)
            .map((line) => this.normalizeReferenceText(line))
            .filter(Boolean)
            .slice(0, nextParagraphCount);

        return {
            previousText: previousLines.join('\n\n'),
            nextText: nextLines.join('\n\n')
        };
    }

    static normalizeReferenceText(text) {
        return String(text || '')
            .replace(/\r\n/g, '\n')
            .replace(/\u0007/g, ' ')
            .replace(/[ \t]+/g, ' ')
            .replace(/\n+/g, ' ')
            .trim();
    }

    static buildBodyParagraphsXml(text) {
        const normalized = this.normalizeMathAwareText(text);
        return normalized.split('\n').map((line) => {
            if (!line.trim()) {
                return '<w:p/>';
            }

            return this.buildStyledParagraphXml(line, this.getBodyStyleBuiltIn(), true);
        });
    }

    static buildStyledParagraphXml(text, styleId, enableFormulas) {
        const inlineXml = enableFormulas
            ? this.buildParagraphInlineXml(text)
            : this.buildPlainRunXml(text);
        const paragraphProperties = styleId
            ? `<w:pPr><w:pStyle w:val="${this.escapeXmlAttribute(styleId)}"/></w:pPr>`
            : '';
        return `<w:p>${paragraphProperties}${inlineXml || '<w:r/>'}</w:p>`;
    }

    static buildParagraphInlineXml(text) {
        return this.segmentTextForMath(text)
            .map((segment) => {
                if (segment.type === 'formula') {
                    return this.buildInlineMathXml(segment.value);
                }

                return this.buildPlainRunXml(segment.value);
            })
            .join('');
    }

    static segmentTextForMath(text) {
        const source = String(text || '');
        const segments = [];
        const explicitFormulaPattern = /(\$\$[\s\S]+?\$\$|\$[^$\n]+\$|\\\([\s\S]+?\\\)|\\\[[\s\S]+?\\\])/g;
        let lastIndex = 0;
        let match = explicitFormulaPattern.exec(source);

        while (match) {
            if (match.index > lastIndex) {
                segments.push(...this.segmentBareFormulaTokens(source.slice(lastIndex, match.index)));
            }

            segments.push({
                type: 'formula',
                value: this.stripFormulaDelimiters(match[0])
            });

            lastIndex = match.index + match[0].length;
            match = explicitFormulaPattern.exec(source);
        }

        if (lastIndex < source.length) {
            segments.push(...this.segmentBareFormulaTokens(source.slice(lastIndex)));
        }

        return segments.filter((segment) => segment.value);
    }

    static segmentBareFormulaTokens(text) {
        const source = String(text || '');
        const trimmedSource = source.trim();
        if (/^\\(?:sum|int|lim|overbrace|underbrace)\b/.test(trimmedSource)) {
            return [{
                type: 'formula',
                value: trimmedSource
            }];
        }

        const formulaTokenPattern = /(\\(?:frac|sqrt)(?:\[[^\]]+\])?(?:\{[^{}]*\}){1,2}|\\(?:sum|int|lim|overbrace|underbrace)(?:_\{[^{}]*\}|_[A-Za-z0-9])?(?:\^\{[^{}]*\}|\^[A-Za-z0-9])?(?:\{[^{}]*\})*|\\(?:alpha|beta|gamma|delta|epsilon|theta|lambda|mu|pi|rho|sigma|phi|omega|Alpha|Beta|Gamma|Delta|Theta|Lambda|Pi|Sigma|Phi|Omega|to|leftarrow|rightarrow|infty|cdot|cdots|times|pm|leq|geq|neq|sin|cos|tan|cot|sec|csc|log|ln|exp)(?:_\{[^{}]*\}|_[A-Za-z0-9])?(?:\^\{[^{}]*\}|\^[A-Za-z0-9])?|\b\S*[\^_]\S*\b|\b\S+\/\S+\b)/g;
        const segments = [];
        let lastIndex = 0;
        let match = formulaTokenPattern.exec(source);

        while (match) {
            if (match.index > lastIndex) {
                segments.push({
                    type: 'text',
                    value: source.slice(lastIndex, match.index)
                });
            }

            segments.push({
                type: 'formula',
                value: match[0]
            });

            lastIndex = match.index + match[0].length;
            match = formulaTokenPattern.exec(source);
        }

        if (lastIndex < source.length) {
            segments.push({
                type: 'text',
                value: source.slice(lastIndex)
            });
        }

        return segments;
    }

    static stripFormulaDelimiters(formula) {
        const source = String(formula || '').trim();
        if (source.startsWith('$$') && source.endsWith('$$')) {
            return source.slice(2, -2).trim();
        }

        if (source.startsWith('$') && source.endsWith('$')) {
            return source.slice(1, -1).trim();
        }

        if ((source.startsWith('\\(') && source.endsWith('\\)')) || (source.startsWith('\\[') && source.endsWith('\\]'))) {
            return source.slice(2, -2).trim();
        }

        return source;
    }

    static buildInlineMathXml(formulaText, options = {}) {
        const parsedMath = this.parseOmmlMath(String(formulaText || '').trim(), options);
        return `<m:oMath>${parsedMath || this.buildMathRunXml(formulaText)}</m:oMath>`;
    }

    static parseOmmlMath(expression, options = {}) {
        const source = this.normalizeFormulaSource(expression);
        if (!source) {
            return '';
        }

        const topLevelFraction = options.allowTopLevelFraction === false
            ? null
            : this.splitTopLevelFraction(source);
        if (topLevelFraction) {
            return this.buildFractionMathXml(
                this.parseOmmlMath(topLevelFraction.numerator, options),
                this.parseOmmlMath(topLevelFraction.denominator, options)
            );
        }

        let index = 0;
        const parser = {
            peek: () => source[index] || '',
            next: () => source[index++] || '',
            eof: () => index >= source.length
        };

        const parseSequence = (stopChar = '') => {
            const nodes = [];

            while (!parser.eof()) {
                const char = parser.peek();
                if (stopChar && char === stopChar) {
                    break;
                }

                if (char === ' ') {
                    parser.next();
                    nodes.push(this.buildMathRunXml(' '));
                    continue;
                }

                nodes.push(parseNode());
            }

            return nodes.join('');
        };

        const parseNode = () => {
            let base = parseBase();
            let subXml = '';
            let supXml = '';

            while (!parser.eof()) {
                const marker = parser.peek();
                if (marker !== '^' && marker !== '_') {
                    break;
                }

                parser.next();
                const scriptXml = parseScriptArgument();
                if (marker === '_') {
                    subXml = scriptXml;
                } else {
                    supXml = scriptXml;
                }
            }

            return this.applyMathScripts(base, subXml, supXml);
        };

        const parseBase = () => {
            const char = parser.peek();
            if (!char) {
                return '';
            }

            if (char === '{') {
                parser.next();
                const groupXml = parseSequence('}');
                if (parser.peek() === '}') {
                    parser.next();
                }
                return groupXml || this.buildMathRunXml('');
            }

            if (char === '(' || char === '[') {
                return parseBracketedArgument(char);
            }

            if (char === '\\') {
                return parseCommand();
            }

            if (this.isMathOperatorChar(char)) {
                parser.next();
                return this.buildMathRunXml(char);
            }

            return this.buildMathRunXml(parseTextToken());
        };

        const parseCommand = () => {
            parser.next();
            let name = '';

            while (!parser.eof() && /[A-Za-z]/.test(parser.peek())) {
                name += parser.next();
            }

            if (name === 'frac') {
                const numeratorXml = parseRequiredGroupArgument();
                const denominatorXml = parseRequiredGroupArgument();
                return this.buildFractionMathXml(numeratorXml, denominatorXml);
            }

            if (name === 'sqrt') {
                const degreeXml = parseOptionalBracketArgument();
                const radicandXml = parseRequiredGroupArgument();
                return this.buildRadicalMathXml(radicandXml, degreeXml);
            }

            if (name === 'sum' || name === 'int') {
                const { subXml, supXml } = parseOptionalScripts();
                const bodyXml = parseRemainingMathExpression();
                const operatorChar = name === 'sum' ? '∑' : '∫';
                const limitLocation = name === 'sum' ? 'undOvr' : 'subSup';
                return this.buildNaryMathXml(operatorChar, bodyXml, subXml, supXml, limitLocation);
            }

            if (name === 'lim') {
                const { subXml, supXml } = parseOptionalScripts();
                const limitXml = this.buildLimitOperatorMathXml('lim', subXml, supXml);
                const bodyXml = parseOperatorArgument();
                return bodyXml
                    ? `${limitXml}${this.buildMathRunXml(' ')}${bodyXml}`
                    : limitXml;
            }

            if (name === 'overbrace' || name === 'underbrace') {
                const baseXml = parseRequiredGroupArgument();
                const { subXml, supXml } = parseOptionalScripts();
                const isOverbrace = name === 'overbrace';
                const braceXml = this.buildGroupCharacterMathXml(baseXml, isOverbrace ? {
                    char: '⏞',
                    position: 'top',
                    verticalJustification: 'bot'
                } : {
                    char: '⏟',
                    position: 'bot',
                    verticalJustification: 'top'
                });
                return this.applyMathScripts(braceXml, subXml, supXml);
            }

            if (['text', 'mathrm', 'mathit', 'mathbf', 'mathsf', 'operatorname'].includes(name)) {
                return parseRequiredGroupArgument();
            }

            const greekChar = this.getMathCommandReplacement(name);
            if (greekChar) {
                return this.buildMathRunXml(greekChar);
            }

            if (!name) {
                return this.buildMathRunXml('\\');
            }

            return this.buildMathRunXml(name);
        };

        const parseOptionalScripts = () => {
            let subXml = '';
            let supXml = '';

            while (!parser.eof()) {
                skipSpaces();
                const marker = parser.peek();
                if (marker !== '^' && marker !== '_') {
                    break;
                }

                parser.next();
                const scriptXml = parseScriptArgument();
                if (marker === '_') {
                    subXml = scriptXml;
                } else {
                    supXml = scriptXml;
                }
            }

            return { subXml, supXml };
        };

        const parseOperatorArgument = () => {
            skipSpaces();
            if (parser.eof()) {
                return '';
            }

            const char = parser.peek();
            if (char === '{') {
                return parseRequiredGroupArgument();
            }

            if (char === '(' || char === '[') {
                return parseBracketedArgument(char);
            }

            return parseNode();
        };

        const parseRemainingMathExpression = () => {
            skipSpaces();
            if (parser.eof()) {
                return '';
            }

            return parseSequence();
        };

        const parseRequiredGroupArgument = () => {
            if (parser.peek() !== '{') {
                return parseScriptArgument();
            }

            parser.next();
            const groupXml = parseSequence('}');
            if (parser.peek() === '}') {
                parser.next();
            }

            return groupXml || this.buildMathRunXml('');
        };

        const parseOptionalBracketArgument = () => {
            if (parser.peek() !== '[') {
                return '';
            }

            parser.next();
            const groupXml = parseSequence(']');
            if (parser.peek() === ']') {
                parser.next();
            }

            return groupXml || '';
        };

        const parseBracketedArgument = (openChar) => {
            const closeCharMap = {
                '(': ')',
                '[': ']'
            };

            const closeChar = closeCharMap[openChar];
            parser.next();
            const innerXml = parseSequence(closeChar);
            if (parser.peek() === closeChar) {
                parser.next();
            }

            return this.buildDelimiterMathXml(innerXml || this.buildMathRunXml(''), openChar, closeChar);
        };

        const parseScriptArgument = () => {
            if (parser.eof()) {
                return this.buildMathRunXml('');
            }

            const char = parser.peek();
            if (char === '{') {
                parser.next();
                const groupXml = parseSequence('}');
                if (parser.peek() === '}') {
                    parser.next();
                }
                return groupXml || this.buildMathRunXml('');
            }

            if (char === '\\') {
                return parseCommand();
            }

            if (this.isMathOperatorChar(char)) {
                parser.next();
                return this.buildMathRunXml(char);
            }

            parser.next();
            return this.buildMathRunXml(char);
        };

        const skipSpaces = () => {
            while (!parser.eof() && parser.peek() === ' ') {
                parser.next();
            }
        };

        const parseTextToken = () => {
            let token = '';

            while (!parser.eof()) {
                const char = parser.peek();
                if (!char || char === '{' || char === '}' || char === '^' || char === '_' || char === '\\' || this.isMathOperatorChar(char)) {
                    break;
                }

                token += parser.next();
            }

            return token || parser.next();
        };

        return parseSequence();
    }

    static getMathCommandReplacement(commandName) {
        const commandMap = {
            alpha: 'α',
            beta: 'β',
            gamma: 'γ',
            delta: 'δ',
            epsilon: 'ε',
            theta: 'θ',
            lambda: 'λ',
            mu: 'μ',
            pi: 'π',
            rho: 'ρ',
            sigma: 'σ',
            phi: 'φ',
            omega: 'ω',
            Alpha: 'Α',
            Beta: 'Β',
            Gamma: 'Γ',
            Delta: 'Δ',
            Theta: 'Θ',
            Lambda: 'Λ',
            Pi: 'Π',
            Sigma: 'Σ',
            Phi: 'Φ',
            Omega: 'Ω',
            to: '→',
            leftarrow: '←',
            rightarrow: '→',
            infty: '∞',
            cdot: '·',
            cdots: '⋯',
            times: '×',
            pm: '±',
            leq: '≤',
            geq: '≥',
            neq: '≠',
            sin: 'sin',
            cos: 'cos',
            tan: 'tan',
            cot: 'cot',
            sec: 'sec',
            csc: 'csc',
            log: 'log',
            ln: 'ln',
            exp: 'exp',
            approx: '≈',
            sim: '∼',
            simeq: '≃',
            cong: '≅',
            equiv: '≡',
            propto: '∝',
            ne: '≠',
            le: '≤',
            ge: '≥',
            ll: '≪',
            gg: '≫',
            div: '÷',
            circ: '∘',
            bullet: '∙',
            ast: '∗',
            prime: '′',
            ldots: '…',
            vdots: '⋮',
            ddots: '⋱',
            partial: '∂',
            nabla: '∇',
            forall: '∀',
            exists: '∃',
            emptyset: '∅',
            angle: '∠',
            degree: '°',
            subset: '⊂',
            supset: '⊃',
            subseteq: '⊆',
            supseteq: '⊇',
            cup: '∪',
            cap: '∩',
            in: '∈',
            notin: '∉',
            ni: '∋',
            implies: '⇒',
            impliesleft: '⇐',
            iff: '⇔',
            mapsto: '↦',
            leftarrow: '←',
            rightarrow: '→',
            leftrightarrow: '↔',
            uparrow: '↑',
            downarrow: '↓',
            perp: '⊥',
            parallel: '∥',
            triangle: '△',
            box: '□',
            diamond: '◇',
            aleph: 'ℵ',
            ell: 'ℓ',
            Re: 'ℜ',
            Im: 'ℑ',
            wp: '℘',
            otimes: '⊗',
            oplus: '⊕',
            oslash: '⊘',
            odot: '⊙',
            sum: '∑',
            prod: '∏',
            coprod: '∐',
            int: '∫',
            iint: '∬',
            iiint: '∭',
            oint: '∮',
            max: 'max',
            min: 'min',
            sup: 'sup',
            inf: 'inf',
            det: 'det',
            dim: 'dim',
            hom: 'hom',
            ker: 'ker',
            deg: 'deg',
            arg: 'arg',
            lim: 'lim',
            liminf: 'lim inf',
            limsup: 'lim sup'
        };

        return commandMap[commandName] || '';
    }

    static normalizeFormulaSource(expression) {
        let source = String(expression || '').trim();
        if (!source) {
            return '';
        }

        source = source
            .replace(/\\left\b/g, '')
            .replace(/\\right\b/g, '')
            .replace(/\\(?:,|!|;|:|quad|qquad)/g, ' ')
            .replace(/\\\s+/g, ' ')
            .replace(/\\(?:text|mathrm|mathit|mathbf|mathsf|operatorname)\{([^{}]*)\}/g, '$1')
            .replace(/\\([%_#&{}])/g, '$1')
            // Strip \ before non-letter/non-backslash chars (\381→381, \·→·, etc.)
            .replace(/\\(\d)/g, '$1')
            .replace(/\\([^\x00-\x7F])/g, '$1')
            .replace(/\s{2,}/g, ' ')
            .trim();

        return source;
    }

    static normalizeUnitFractions(text) {
        // Conservative auto-normalize during OMML pipeline. Only converts
        // \frac{arg1}{arg2} when at least one argument has a clear unit marker
        // (multi-letter, superscript, or special symbol). This avoids
        // false-positives on mathematical variables like \frac{a}{b}.
        return String(text || '').replace(
            /\\frac\{([^{}]{1,30})\}\{([^{}]{1,30})\}/g,
            (match, num, den) => {
                if (DocumentUtils.isUnitFraction(num, den)) {
                    return `${num.trim()}/${den.trim()}`;
                }
                return match;
            }
        );
    }

    static isUnitFraction(num, den) {
        const a = (num || '').trim();
        const b = (den || '').trim();
        if (!a || !b) return false;
        if (a.length > 25 || b.length > 25) return false;

        // Neither argument may contain mathematical operators
        if (/[+\-*=><]/.test(a) || /[+\-*=><]/.test(b)) return false;

        // Both must consist of unit-expression characters
        const unitCharRe = /^[a-zA-Z0-9\u4e00-\u9fff\s^_{}\\·°′″‰%.,;:()]+$/;
        if (!unitCharRe.test(a) || !unitCharRe.test(b)) return false;

        // At least one argument must have a clear unit marker — multiple
        // letters, a superscript/subscript, or a special symbol.  This
        // prevents single-letter variables (a, b, x, y) from being treated
        // as units.
        const hasUnitMarker = (s) => (
            /^[a-zA-Z]{2,}/.test(s)      // multi-letter like kg, mg, mL
            || /[\^_]/.test(s)            // superscript/subscript like m^3, m^2
            || /[·°′″‰]/.test(s)          // unit symbols like m^2·℃
        );
        return hasUnitMarker(a) || hasUnitMarker(b);
    }

    static normalizeMathAwareText(text) {
        let source = String(text || '').replace(/\r\n/g, '\n').trim();
        if (!source) {
            return '';
        }

        source = source
            .replace(/\\r\\n/g, '\n')
            .replace(/\\n(?=\s|$)/g, '\n')
            // Convert LaTeX line break \\ + space to real newline
            .replace(/\\\\ /g, '\n');

        let previousSource = '';
        while (source !== previousSource) {
            previousSource = source;
            source = source.replace(/\\(?:text|mathrm|mathit|mathbf|mathsf|operatorname)\{([^{}]*)\}/g, '$1');
        }

        // Normalize \frac{unit}{unit} to unit/unit before OMML conversion
        source = this.normalizeUnitFractions(source);

        source = this.collapseRepeatedMathLines(source);

        source = this.normalizeUnicodeScripts(source);
        return source.trim();
    }

    static collapseRepeatedMathLines(text) {
        const lines = String(text || '').split('\n');
        const collapsed = [];
        let lastNonEmptyLine = '';

        lines.forEach((line) => {
            const trimmed = line.trim();
            const isRepeatedMathLikeLine = trimmed
                && lastNonEmptyLine
                && trimmed === lastNonEmptyLine
                && (
                    /\\[A-Za-z]+/.test(trimmed)
                    || /[=_^]/.test(trimmed)
                    || /\b\d+\s*\/\s*\d+\b/.test(trimmed)
                );

            if (isRepeatedMathLikeLine) {
                while (collapsed.length && !collapsed[collapsed.length - 1].trim()) {
                    collapsed.pop();
                }
                return;
            }

            if (!trimmed) {
                if (collapsed.length && collapsed[collapsed.length - 1].trim()) {
                    collapsed.push(line);
                }
                return;
            }

            collapsed.push(line);
            lastNonEmptyLine = trimmed;
        });

        return collapsed.join('\n');
    }

    static normalizeUnicodeScripts(text) {
        const superscriptMap = { '\u2070': '0', '\u00B9': '1', '\u00B2': '2', '\u00B3': '3', '\u2074': '4', '\u2075': '5', '\u2076': '6', '\u2077': '7', '\u2078': '8', '\u2079': '9' };
        const subscriptMap = { '\u2080': '0', '\u2081': '1', '\u2082': '2', '\u2083': '3', '\u2084': '4', '\u2085': '5', '\u2086': '6', '\u2087': '7', '\u2088': '8', '\u2089': '9' };
        return String(text || '')
            .replace(/[\u2070\u00B9\u00B2\u00B3\u2074\u2075\u2076\u2077\u2078\u2079]/g, (match) => '^' + superscriptMap[match])
            .replace(/[\u2080\u2081\u2082\u2083\u2084\u2085\u2086\u2087\u2088\u2089]/g, (match) => '_' + subscriptMap[match]);
    }

    static isMathOperatorChar(char) {
        return /[=+\-*/()[\],.:;<>]/.test(char);
    }

    static buildMathRunXml(text) {
        return `<m:r><m:t>${this.escapeXmlText(String(text || ''))}</m:t></m:r>`;
    }

    static buildFractionMathXml(numeratorXml, denominatorXml) {
        const numerator = numeratorXml || this.buildMathRunXml('');
        const denominator = denominatorXml || this.buildMathRunXml('');
        return `<m:f><m:num>${numerator}</m:num><m:den>${denominator}</m:den></m:f>`;
    }

    static buildRadicalMathXml(radicandXml, degreeXml = '') {
        const radicand = radicandXml || this.buildMathRunXml('');
        if (degreeXml) {
            return `<m:rad><m:deg>${degreeXml}</m:deg><m:e>${radicand}</m:e></m:rad>`;
        }

        return `<m:rad><m:radPr><m:degHide m:val="1"/></m:radPr><m:deg/><m:e>${radicand}</m:e></m:rad>`;
    }

    static buildNaryMathXml(operatorChar, bodyXml, subXml = '', supXml = '', limitLocation = 'undOvr') {
        const expression = bodyXml || this.buildMathRunXml('');
        const properties = [
            `<m:chr m:val="${this.escapeXmlAttribute(operatorChar)}"/>`,
            `<m:limLoc m:val="${this.escapeXmlAttribute(limitLocation)}"/>`,
            '<m:grow m:val="1"/>'
        ].join('');

        const parts = [
            '<m:nary>',
            `<m:naryPr>${properties}</m:naryPr>`
        ];

        if (subXml) {
            parts.push(`<m:sub>${subXml}</m:sub>`);
        }

        if (supXml) {
            parts.push(`<m:sup>${supXml}</m:sup>`);
        }

        parts.push(`<m:e>${expression}</m:e>`);
        parts.push('</m:nary>');
        return parts.join('');
    }

    static buildLimitOperatorMathXml(baseText, subXml = '', supXml = '') {
        const baseXml = this.buildMathRunXml(baseText);

        if (subXml && supXml) {
            return this.applyMathScripts(baseXml, subXml, supXml);
        }

        if (subXml) {
            return `<m:limLow><m:e>${baseXml}</m:e><m:lim>${subXml}</m:lim></m:limLow>`;
        }

        if (supXml) {
            return `<m:limUpp><m:e>${baseXml}</m:e><m:lim>${supXml}</m:lim></m:limUpp>`;
        }

        return baseXml;
    }

    static buildDelimiterMathXml(innerXml, beginChar, endChar) {
        const content = innerXml || this.buildMathRunXml('');
        return `<m:d><m:dPr><m:begChr m:val="${this.escapeXmlAttribute(beginChar)}"/><m:endChr m:val="${this.escapeXmlAttribute(endChar)}"/><m:grow m:val="1"/></m:dPr><m:e>${content}</m:e></m:d>`;
    }

    static buildGroupCharacterMathXml(baseXml, options = {}) {
        const expression = baseXml || this.buildMathRunXml('');
        const chr = options.char || '⏞';
        const position = options.position || 'top';
        const verticalJustification = options.verticalJustification || (position === 'top' ? 'bot' : 'top');

        return `<m:groupChr><m:groupChrPr><m:chr m:val="${this.escapeXmlAttribute(chr)}"/><m:pos m:val="${this.escapeXmlAttribute(position)}"/><m:vertJc m:val="${this.escapeXmlAttribute(verticalJustification)}"/></m:groupChrPr><m:e>${expression}</m:e></m:groupChr>`;
    }

    static applyMathScripts(baseXml, subXml = '', supXml = '') {
        if (subXml && supXml) {
            return `<m:sSubSup><m:e>${baseXml}</m:e><m:sub>${subXml}</m:sub><m:sup>${supXml}</m:sup></m:sSubSup>`;
        }

        if (subXml) {
            return `<m:sSub><m:e>${baseXml}</m:e><m:sub>${subXml}</m:sub></m:sSub>`;
        }

        if (supXml) {
            return `<m:sSup><m:e>${baseXml}</m:e><m:sup>${supXml}</m:sup></m:sSup>`;
        }

        return baseXml;
    }

    static splitTopLevelFraction(expression) {
        const source = String(expression || '').trim();
        if (!source || !source.includes('/')) {
            return null;
        }

        // Avoid turning a whole equation into one giant fraction just because
        // it ends with a unit like m^3/(m^2·h).
        if (this.hasTopLevelRelationOperator(source)) {
            return null;
        }

        let braceDepth = 0;
        let bracketDepth = 0;
        let parenDepth = 0;

        for (let index = 0; index < source.length; index += 1) {
            const char = source[index];
            const previousChar = index > 0 ? source[index - 1] : '';

            if (char === '\\') {
                index += 1;
                continue;
            }

            if (char === '{') {
                braceDepth += 1;
                continue;
            }

            if (char === '}') {
                braceDepth = Math.max(0, braceDepth - 1);
                continue;
            }

            if (char === '[') {
                bracketDepth += 1;
                continue;
            }

            if (char === ']') {
                bracketDepth = Math.max(0, bracketDepth - 1);
                continue;
            }

            if (char === '(') {
                parenDepth += 1;
                continue;
            }

            if (char === ')') {
                parenDepth = Math.max(0, parenDepth - 1);
                continue;
            }

            if (
                char === '/'
                && previousChar !== '\\'
                && braceDepth === 0
                && bracketDepth === 0
                && parenDepth === 0
            ) {
                const numerator = source.slice(0, index).trim();
                const denominator = source.slice(index + 1).trim();

                if (numerator && denominator) {
                    if (
                        this.isUnitLikeExpression(numerator)
                        || this.isUnitLikeExpression(denominator)
                        || this.isLikelyInlineUnitRatio(numerator, denominator)
                    ) {
                        return null;
                    }

                    if (!this.isSafeAutoFraction(numerator, denominator)) {
                        return null;
                    }

                    return { numerator, denominator };
                }
            }
        }

        return null;
    }

    static hasTopLevelRelationOperator(expression) {
        const source = String(expression || '');
        let braceDepth = 0;
        let bracketDepth = 0;
        let parenDepth = 0;

        for (let index = 0; index < source.length; index += 1) {
            const char = source[index];

            if (char === '\\') {
                const command = source.slice(index + 1).match(/^[A-Za-z]+/)?.[0] || '';
                if (['approx', 'sim', 'simeq', 'cong', 'equiv', 'leq', 'geq', 'neq', 'le', 'ge', 'ne'].includes(command)) {
                    return true;
                }
                index += command ? command.length : 1;
                continue;
            }

            if (char === '{') braceDepth += 1;
            else if (char === '}') braceDepth = Math.max(0, braceDepth - 1);
            else if (char === '[') bracketDepth += 1;
            else if (char === ']') bracketDepth = Math.max(0, bracketDepth - 1);
            else if (char === '(') parenDepth += 1;
            else if (char === ')') parenDepth = Math.max(0, parenDepth - 1);
            else if (braceDepth === 0 && bracketDepth === 0 && parenDepth === 0 && /[=≈≃≅≡<>≤≥]/.test(char)) {
                return true;
            }
        }

        return false;
    }

    static isSafeAutoFraction(numerator, denominator) {
        const left = String(numerator || '').trim();
        const right = String(denominator || '').trim();
        if (!left || !right) {
            return false;
        }

        if (/[=≈≃≅≡<>≤≥]/.test(left + right)) {
            return false;
        }

        if (left.length > 80 || right.length > 80) {
            return false;
        }

        return true;
    }

    static isLikelyInlineUnitRatio(numerator, denominator) {
        const left = this.stripOuterGrouping(numerator);
        const right = this.stripOuterGrouping(denominator);
        return this.isUnitLikeExpression(left) || this.isUnitLikeExpression(right);
    }

    static isUnitLikeExpression(value) {
        const source = this.stripOuterGrouping(value);
        if (!source || source.length > 32) {
            return false;
        }

        if (/^\d+(?:\.\d+)?$/.test(source)) {
            return false;
        }

        if (/[=+<>]/.test(source)) {
            return false;
        }

        const normalized = source
            .replace(/\\(?:cdot|times|,|;|:|quad|qquad)/g, '·')
            .replace(/\s+/g, '');

        return /^[A-Za-z%‰°′″μµΩ℃℉·*.^_{}0-9]+$/.test(normalized)
            && /[A-Za-zμµΩ℃℉%‰°′″]/.test(normalized)
            && (
                /[·*.]/.test(normalized)
                || /[\^_]/.test(normalized)
                || /^[A-Za-zμµΩ℃℉%‰°′″]{1,8}(?:\^\{?\d+\}?|_\{?[A-Za-z0-9]+\}?)?$/.test(normalized)
            );
    }

    static stripOuterGrouping(value) {
        let source = String(value || '').trim();
        let changed = true;

        while (changed) {
            changed = false;
            if (
                (source.startsWith('(') && source.endsWith(')'))
                || (source.startsWith('{') && source.endsWith('}'))
                || (source.startsWith('[') && source.endsWith(']'))
            ) {
                source = source.slice(1, -1).trim();
                changed = true;
            }
        }

        return source;
    }

    static buildPlainRunXml(text) {
        if (!text) {
            return '';
        }

        const escaped = this.escapeXmlText(String(text));
        const preserve = /^\s|\s$|\s{2,}/.test(text) ? ' xml:space="preserve"' : '';
        return `<w:r><w:t${preserve}>${escaped}</w:t></w:r>`;
    }

    static buildOoxmlPackage(bodyXml) {
        return `<pkg:package xmlns:pkg="http://schemas.microsoft.com/office/2006/xmlPackage">
<pkg:part pkg:name="/_rels/.rels" pkg:contentType="application/vnd.openxmlformats-package.relationships+xml" pkg:padding="512">
<pkg:xmlData>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
</Relationships>
</pkg:xmlData>
</pkg:part>
<pkg:part pkg:name="/word/document.xml" pkg:contentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml">
<pkg:xmlData>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math">
<w:body>${bodyXml}</w:body>
</w:document>
</pkg:xmlData>
</pkg:part>
</pkg:package>`;
    }

    static escapeXmlText(value) {
        return String(value || '')
            .replace(/&/g, '&amp;')
            .replace(/</g, '&lt;')
            .replace(/>/g, '&gt;');
    }

    static escapeXmlAttribute(value) {
        return this.escapeXmlText(value)
            .replace(/"/g, '&quot;')
            .replace(/'/g, '&apos;');
    }
}

window.DocumentUtils = DocumentUtils;
