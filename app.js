(function () {
    'use strict';

    const apiHandler = new APIHandler();
    const insertionPreferenceStorageKey = 'wordai-insert-preference';
    const contextStateStorageKey = 'wordai-context-state';
    const ommlFormulaStorageKey = 'wordai-omml-formula-enabled';
    const maxContextChars = 12000;
    const defaultDataCheckPrompt = '请校核当前选区中的参数、数据、单位、公式变量和计算结果，默认以前文内容为准。只允许修改不一致的数据位、参数符号、单位和公式结果；必须保留原文所有非数据文字、段落顺序、换行、标点和公式数量，不要润色、删减、总结、重排或重写公式。若无需修改，请返回原文。';
    let currentSelectionInfo = null;
    let selectedProfileId = '';
    let activeRequestController = null;
    let currentInsertionPreference = 'body';
    let contextEnabled = true;
    let contextReferenceMode = 'previous';
    let ommlFormulaEnabled = false;
    let currentDocumentContexts = null;
    let selectedContextIds = new Set();
    let ui = {};

    // office.js 走 CDN，加载可能很慢或滞后于 DOM。轮询等待全局 Office 出现后再用 Office.onReady，
    // 避免脚本先跑到导致 "Can't find variable: Office"。
    function bootstrap() {
        const start = Date.now();
        const timeoutMs = 30000;

        function waitForOffice() {
            if (typeof Office !== 'undefined' && Office.onReady) {
                Office.onReady(function () {
                    try {
                        cacheUI();
                        initUI();
                        loadSavedState();
                    } catch (error) {
                        showResult(`初始化失败: ${error.message}`, 'error');
                    }
                });
                return;
            }

            if (Date.now() - start > timeoutMs) {
                cacheUI();
                showResult('Office 库加载超时：请检查网络能否访问 appsforoffice.microsoft.com，然后重新打开任务窗格。', 'error');
                return;
            }

            setTimeout(waitForOffice, 100);
        }

        waitForOffice();
    }

    if (document.readyState === 'loading') {
        document.addEventListener('DOMContentLoaded', bootstrap);
    } else {
        bootstrap();
    }

    function cacheUI() {
        ui = {
            apiProviderSelect: document.getElementById('api-provider'),
            apiKeyInput: document.getElementById('api-key'),
            modelInput: document.getElementById('model-input'),
            apiBaseUrlInput: document.getElementById('api-base-url'),
            configNameInput: document.getElementById('config-name'),
            savedConfigsSelect: document.getElementById('saved-configs'),
            loadConfigBtn: document.getElementById('load-config-btn'),
            newConfigBtn: document.getElementById('new-config-btn'),
            saveConfigBtn: document.getElementById('save-config-btn'),
            deleteConfigBtn: document.getElementById('delete-config-btn'),
            testConnectionBtn: document.getElementById('test-connection-btn'),
            configSummary: document.getElementById('config-summary'),
            providerHint: document.getElementById('provider-hint'),
            baseUrlHint: document.getElementById('base-url-hint'),
            useSelectionCheckbox: document.getElementById('use-selection'),
            selectionModeHint: document.getElementById('selection-mode-hint'),
            getSelectionBtn: document.getElementById('get-selection-btn'),
            selectionMeta: document.getElementById('selection-meta'),
            selectionPreview: document.getElementById('selection-preview'),
            actionTypeSelect: document.getElementById('action-type'),
            userPromptInput: document.getElementById('user-prompt'),
            dataCheckChip: document.getElementById('data-check-chip'),
            contextToggleBtn: document.getElementById('context-toggle-btn'),
            ommlToggleBtn: document.getElementById('omml-toggle-btn'),
            ommlFormulaHint: document.getElementById('omml-formula-hint'),
            formulaToolsBtn: document.getElementById('formula-tools-btn'),
            formulaToolsPopover: document.getElementById('formula-tools-popover'),
            formulaBeautifyBtn: document.getElementById('formula-beautify-btn'),
            formulaAnnotationBtn: document.getElementById('formula-annotation-btn'),
            closeFormulaToolsBtn: document.getElementById('close-formula-tools-btn'),
            formulaToolsStatus: document.getElementById('formula-tools-status'),
            contextControls: document.getElementById('context-controls'),
            contextPickerBtn: document.getElementById('context-picker-btn'),
            contextSummary: document.getElementById('context-summary'),
            contextPopover: document.getElementById('context-popover'),
            contextPopoverHint: document.getElementById('context-popover-hint'),
            contextSectionsStatus: document.getElementById('context-sections-status'),
            contextSectionsList: document.getElementById('context-sections-list'),
            refreshContextBtn: document.getElementById('refresh-context-btn'),
            previousContextBtn: document.getElementById('previous-context-btn'),
            clearContextSelectionBtn: document.getElementById('clear-context-selection-btn'),
            closeContextPopoverBtn: document.getElementById('close-context-popover-btn'),
            insertModeBodyBtn: document.getElementById('insert-mode-body'),
            insertModeHeadingBtn: document.getElementById('insert-mode-heading'),
            headingLevelPanel: document.getElementById('heading-level-panel'),
            headingLevelButtons: document.querySelectorAll('.level-chip'),
            insertionStyleHint: document.getElementById('insertion-style-hint'),
            sendBtn: document.getElementById('send-btn'),
            clearBtn: document.getElementById('clear-btn'),
            cancelRequestBtn: document.getElementById('cancel-request-btn'),
            copyResultBtn: document.getElementById('copy-result-btn'),
            resultMeta: document.getElementById('result-meta'),
            resultDisplay: document.getElementById('result-display'),
            connectionStatus: document.getElementById('connection-status'),
            loadingOverlay: document.getElementById('loading-overlay'),
            promptChips: document.querySelectorAll('.prompt-chip')
        };
    }

    function initUI() {
        ui.apiProviderSelect.addEventListener('change', function () {
            updateProviderHints(this.value);
            syncCurrentConfigFromForm();
        });

        ui.apiKeyInput.addEventListener('input', syncCurrentConfigFromForm);
        ui.modelInput.addEventListener('input', syncCurrentConfigFromForm);
        ui.apiBaseUrlInput.addEventListener('input', syncCurrentConfigFromForm);
        ui.configNameInput.addEventListener('input', syncCurrentConfigFromForm);

        ui.savedConfigsSelect.addEventListener('change', function () {
            ui.loadConfigBtn.disabled = !this.value;
            ui.deleteConfigBtn.disabled = !this.value;
        });

        ui.loadConfigBtn.addEventListener('click', function () {
            const profileId = ui.savedConfigsSelect.value;
            if (!profileId) {
                showConnectionStatus('请选择要加载的已保存配置', 'error');
                return;
            }

            try {
                const profile = apiHandler.applyProfile(profileId);
                fillConfigForm(profile, profile.id);
                renderSavedProfiles(profile.id);
                showConnectionStatus(`已加载配置：${profile.name}`, 'success');
            } catch (error) {
                showConnectionStatus(error.message, 'error');
            }
        });

        ui.newConfigBtn.addEventListener('click', function () {
            selectedProfileId = '';
            ui.savedConfigsSelect.value = '';
            ui.configNameInput.value = '';
            ui.loadConfigBtn.disabled = true;
            ui.deleteConfigBtn.disabled = true;
            syncCurrentConfigFromForm();
            showConnectionStatus('已切换到新的配置草稿', 'success');
        });

        ui.useSelectionCheckbox.addEventListener('change', function () {
            updateSelectionModeHint();
        });

        ui.getSelectionBtn.addEventListener('click', async function () {
            await refreshSelectionPreview();
        });

        ui.contextToggleBtn.addEventListener('click', async function () {
            try {
                await toggleContextMode();
            } catch (error) {
                showResult(`上下文读取失败: ${error.message}`, 'error');
            }
        });

        ui.ommlToggleBtn.addEventListener('click', function () {
            setOmmlFormulaEnabled(!ommlFormulaEnabled);
        });

        ui.formulaToolsBtn.addEventListener('click', toggleFormulaToolsPopover);

        ui.formulaBeautifyBtn.addEventListener('click', async function () {
            try {
                await executeFormulaBeautify();
            } catch (error) {
                showResult(`公式美化失败: ${error.message}`, 'error');
            }
        });

        ui.formulaAnnotationBtn.addEventListener('click', async function () {
            try {
                await executeFormulaAnnotation();
            } catch (error) {
                showResult(`生成注释失败: ${error.message}`, 'error');
            }
        });

        ui.closeFormulaToolsBtn.addEventListener('click', function () {
            ui.formulaToolsPopover.classList.add('hidden');
        });

        ui.contextPickerBtn.addEventListener('click', async function () {
            try {
                await toggleContextPopover();
            } catch (error) {
                showResult(`上下文读取失败: ${error.message}`, 'error');
            }
        });

        ui.refreshContextBtn.addEventListener('click', async function () {
            try {
                await loadDocumentContexts(true);
            } catch (error) {
                showResult(`上下文刷新失败: ${error.message}`, 'error');
            }
        });

        ui.previousContextBtn.addEventListener('click', function () {
            contextReferenceMode = 'previous';
            selectedContextIds = new Set();
            persistContextState();
            updateContextUI();
            renderContextSections();
        });

        ui.clearContextSelectionBtn.addEventListener('click', function () {
            contextReferenceMode = 'document';
            selectedContextIds = new Set();
            persistContextState();
            updateContextUI();
            renderContextSections();
        });

        ui.closeContextPopoverBtn.addEventListener('click', function () {
            setContextPopover(false);
        });

        ui.contextSectionsList.addEventListener('change', function (event) {
            if (!(event.target instanceof HTMLInputElement) || event.target.type !== 'checkbox') {
                return;
            }

            const sectionId = event.target.dataset.sectionId;
            if (!sectionId) {
                return;
            }

            if (event.target.checked) {
                selectedContextIds.add(sectionId);
            } else {
                selectedContextIds.delete(sectionId);
            }

            persistContextState();
            updateContextUI();
        });

        document.addEventListener('click', function (event) {
            // Close formula tools popover on outside click
            if (ui.formulaToolsPopover && !ui.formulaToolsPopover.classList.contains('hidden')) {
                const target = event.target;
                if (target instanceof Element && !ui.formulaToolsPopover.contains(target)
                    && !ui.formulaToolsBtn.contains(target)) {
                    ui.formulaToolsPopover.classList.add('hidden');
                }
            }

            if (!ui.contextPopover || ui.contextPopover.classList.contains('hidden')) {
                return;
            }

            const target = event.target;
            if (
                target instanceof Element
                && (
                    ui.contextControls.contains(target)
                    || ui.contextToggleBtn.contains(target)
                )
            ) {
                return;
            }

            setContextPopover(false);
        });

        ui.insertModeBodyBtn.addEventListener('click', function () {
            setInsertionPreference('body');
        });

        ui.insertModeHeadingBtn.addEventListener('click', function () {
            const nextPreference = currentInsertionPreference.startsWith('heading')
                ? currentInsertionPreference
                : 'heading1';
            setInsertionPreference(nextPreference);
        });

        ui.headingLevelButtons.forEach((button) => {
            button.addEventListener('click', function () {
                setInsertionPreference(`heading${this.dataset.headingLevel}`);
            });
        });

        ui.testConnectionBtn.addEventListener('click', async function () {
            const config = collectConfigFromForm();
            const errorMessage = validateConfig(config);

            if (errorMessage) {
                showConnectionStatus(errorMessage, 'error');
                return;
            }

            showLoading(true);
            try {
                const result = await apiHandler.testConnection(config);
                if (result.switchProvider) {
                    ui.apiProviderSelect.value = result.switchProvider;
                    updateProviderHints(result.switchProvider);
                }
                syncCurrentConfigFromForm();
                showConnectionStatus(result.message, 'success');
                if (result.detail) {
                    showResult(result.detail, 'success');
                }
            } catch (error) {
                showConnectionStatus(error.message, 'error');
            } finally {
                showLoading(false);
            }
        });

        ui.saveConfigBtn.addEventListener('click', function () {
            const config = collectConfigFromForm();
            const errorMessage = validateConfig(config);

            if (errorMessage) {
                showConnectionStatus(errorMessage, 'error');
                return;
            }

            const savedProfile = apiHandler.saveProfile({
                ...config,
                id: selectedProfileId,
                name: config.name || apiHandler.generateProfileName(config)
            });

            fillConfigForm(savedProfile, savedProfile.id);
            renderSavedProfiles(savedProfile.id);
            showConnectionStatus(`配置已保存：${savedProfile.name}`, 'success');
        });

        ui.deleteConfigBtn.addEventListener('click', function () {
            const profileId = ui.savedConfigsSelect.value || selectedProfileId;
            if (!profileId) {
                showConnectionStatus('当前没有可删除的已保存配置', 'error');
                return;
            }

            const profile = apiHandler.getProfile(profileId);
            if (!profile) {
                showConnectionStatus('未找到要删除的配置', 'error');
                return;
            }

            const shouldDelete = window.confirm(`确认删除配置“${profile.name}”吗？`);
            if (!shouldDelete) {
                return;
            }

            apiHandler.deleteProfile(profileId);
            selectedProfileId = '';
            const currentConfig = apiHandler.loadConfig();
            fillConfigForm(currentConfig, apiHandler.getActiveProfileId());
            renderSavedProfiles(apiHandler.getActiveProfileId());
            showConnectionStatus(`已删除配置：${profile.name}`, 'success');
        });

        ui.sendBtn.addEventListener('click', async function () {
            await handleSend();
        });

        ui.userPromptInput.addEventListener('keydown', async function (event) {
            const isShortcut = (event.metaKey || event.ctrlKey) && event.key === 'Enter';
            if (isShortcut) {
                event.preventDefault();
                await handleSend();
            }
        });

        ui.clearBtn.addEventListener('click', function () {
            ui.userPromptInput.value = '';
            ui.actionTypeSelect.value = 'auto';
            showResult('等待操作...', '');
        });

        ui.cancelRequestBtn.addEventListener('click', function () {
            cancelActiveRequest();
        });

        ui.copyResultBtn.addEventListener('click', async function () {
            const text = ui.resultDisplay.textContent.trim();
            if (!text || text === '等待操作...') {
                showResult('当前没有可复制的结果', 'error');
                return;
            }

            try {
                await navigator.clipboard.writeText(text);
                showConnectionStatus('结果已复制到剪贴板', 'success');
            } catch (error) {
                showConnectionStatus(`复制失败: ${error.message}`, 'error');
            }
        });

        ui.promptChips.forEach((chip) => {
            if (chip.id === 'context-toggle-btn' || chip.id === 'omml-toggle-btn') {
                return;
            }

            chip.addEventListener('click', function () {
                const isDataCheckChip = this.id === 'data-check-chip';
                ui.userPromptInput.value = isDataCheckChip
                    ? defaultDataCheckPrompt
                    : (this.dataset.prompt || '');
                ui.actionTypeSelect.value = this.dataset.actionType || 'auto';

                if (isDataCheckChip) {
                    ui.useSelectionCheckbox.checked = true;
                    contextEnabled = true;
                    contextReferenceMode = 'previous';
                    selectedContextIds = new Set();
                    persistContextState();
                    updateContextUI();
                }

                updateSelectionModeHint();
                ui.userPromptInput.focus();
            });
        });
    }

    function collectConfigFromForm() {
        return {
            id: selectedProfileId,
            name: ui.configNameInput.value.trim(),
            provider: ui.apiProviderSelect.value,
            apiKey: ui.apiKeyInput.value.trim(),
            model: ui.modelInput.value.trim(),
            baseURL: ui.apiBaseUrlInput.value.trim()
        };
    }

    function validateConfig(config) {
        if (!config.apiKey) {
            return '请输入 API Key';
        }

        if (!config.model) {
            return '请输入模型名称';
        }

        if (config.baseURL && !isValidHttpUrl(config.baseURL)) {
            return 'API Base URL 格式不正确，请输入完整的 http(s) 地址';
        }

        return '';
    }

    function syncCurrentConfigFromForm() {
        const config = collectConfigFromForm();
        apiHandler.saveConfig(config);
        updateConfigSummary();
    }

    function fillConfigForm(config = {}, profileId = '') {
        selectedProfileId = profileId || config.id || '';

        ui.apiProviderSelect.value = config.provider || 'openai';
        ui.apiKeyInput.value = config.apiKey || '';
        ui.modelInput.value = config.model || '';
        ui.apiBaseUrlInput.value = config.baseURL || '';
        ui.configNameInput.value = config.name || '';

        updateProviderHints(ui.apiProviderSelect.value);
        ui.savedConfigsSelect.value = selectedProfileId;
        ui.loadConfigBtn.disabled = !ui.savedConfigsSelect.value;
        ui.deleteConfigBtn.disabled = !ui.savedConfigsSelect.value;
        syncCurrentConfigFromForm();
    }

    function renderSavedProfiles(selectedId = '') {
        const profiles = apiHandler.getProfiles();
        ui.savedConfigsSelect.innerHTML = '<option value="">当前未绑定已保存配置</option>';

        profiles.forEach((profile) => {
            const option = document.createElement('option');
            option.value = profile.id;
            option.textContent = `${profile.name} · ${getProviderLabel(profile.provider)}`;
            ui.savedConfigsSelect.appendChild(option);
        });

        if (selectedId) {
            ui.savedConfigsSelect.value = selectedId;
        }

        ui.loadConfigBtn.disabled = !ui.savedConfigsSelect.value;
        ui.deleteConfigBtn.disabled = !ui.savedConfigsSelect.value;
        updateConfigSummary();
    }

    function updateProviderHints(provider) {
        if (provider === 'anthropic') {
            ui.apiKeyInput.placeholder = 'sk-ant-...';
            ui.modelInput.placeholder = '例如：claude-3-5-sonnet-20241022';
            ui.providerHint.textContent = 'Anthropic 兼容协议会调用 /messages。只有你的网关本身兼容 Anthropic Messages 时，才选择这一项。';
            ui.apiBaseUrlInput.placeholder = '例如：https://api.anthropic.com/v1 或 https://your-gateway.example.com/v1';
            ui.baseUrlHint.textContent = '留空时使用官方 Anthropic 地址；如接第三方网关，请填写兼容 Anthropic Messages 协议的 Base URL。';
        } else {
            ui.apiKeyInput.placeholder = 'sk-...';
            ui.modelInput.placeholder = '例如：gpt-4o / gpt-4.1 / o4-mini';
            ui.providerHint.textContent = 'OpenAI 兼容协议会调用 /chat/completions。像 OpenRouter、硅基流动等兼容 chat/completions 的网关，一般都选这一项。';
            ui.apiBaseUrlInput.placeholder = '例如：https://api.openai.com/v1 或 https://openrouter.ai/api/v1';
            ui.baseUrlHint.textContent = '留空时使用官方 OpenAI 地址；如接兼容服务，请填写聊天补全协议的 Base URL。';
        }
    }

    function updateConfigSummary() {
        const config = collectConfigFromForm();
        const providerLabel = getProviderLabel(config.provider);
        const profileLabel = config.name || (selectedProfileId ? '已保存配置' : '未命名草稿');
        const modelLabel = config.model || '未填写模型';
        const baseURLLabel = summarizeBaseURL(config.baseURL);
        const keyLabel = config.apiKey ? maskSecret(config.apiKey) : '未填写 Key';

        ui.configSummary.textContent = `${profileLabel} · ${providerLabel} · ${modelLabel} · ${baseURLLabel} · ${keyLabel}`;
    }

    async function refreshSelectionPreview() {
        try {
            currentSelectionInfo = await DocumentUtils.getSelectionInfo();
            updateSelectionUI(currentSelectionInfo);
        } catch (error) {
            showResult(`获取选区失败: ${error.message}`, 'error');
        }
    }

    function updateSelectionUI(selectionInfo) {
        const text = selectionInfo?.text || '';
        ui.selectionPreview.textContent = text || '（当前没有选中文本，将在光标处执行插入或格式设置）';
        ui.selectionMeta.textContent = text
            ? `已选中 ${text.length} 个字符`
            : '当前未选中文本';
    }

    async function handleSend() {
        const prompt = ui.userPromptInput.value.trim();
        if (!prompt) {
            showResult('请输入指令', 'error');
            return;
        }

        const actionType = ui.actionTypeSelect.value;
        const insertionPreference = getInsertionPreference();
        const needsSelectionContext = contextEnabled && contextReferenceMode === 'previous';
        const dataCheckMode = isDataCheckPrompt(prompt);
        let config = collectConfigFromForm();

        showLoading(true);
        try {
            let selectionInfo = null;
            if (ui.useSelectionCheckbox.checked || needsSelectionContext) {
                selectionInfo = await DocumentUtils.getSelectionInfo();
                currentSelectionInfo = selectionInfo;
                updateSelectionUI(selectionInfo);
            }

            if (dataCheckMode && (!selectionInfo || selectionInfo.isEmpty)) {
                throw new Error('请先选中需要校核的数据内容，再使用“数据校核”');
            }

            const context = {
                selectedText: selectionInfo?.text || '',
                hasSelection: Boolean(selectionInfo && !selectionInfo.isEmpty),
                insertionPreference,
                ommlFormulaEnabled,
                contextReferenceMode,
                dataCheckMode
            };

            if (ommlFormulaEnabled && selectionInfo && !selectionInfo.isEmpty) {
                try {
                    const selectionOoxml = await DocumentUtils.getSelectionOoxml();
                    context.hasMathContent = DocumentUtils.hasMathContentInOoxml(selectionOoxml);
                } catch {
                    context.hasMathContent = false;
                }
            }

            let operation = null;
            if (CommandParser.canHandleDirectly(prompt, actionType, insertionPreference)) {
                operation = CommandParser.parse(prompt, actionType);
            } else {
                const errorMessage = validateConfig(config);
                if (errorMessage) {
                    throw new Error(errorMessage);
                }

                if (contextEnabled) {
                    Object.assign(context, await buildDocumentReferenceContext());
                }

                syncCurrentConfigFromForm();
                config = collectConfigFromForm();
                activeRequestController = new AbortController();
                setCancelableRequestState(true);
                operation = await apiHandler.sendMessage(prompt, {
                    actionType,
                    context,
                    config,
                    signal: activeRequestController.signal
                });
                setCancelableRequestState(false);
            }

            operation = normalizeOperationForExecution(
                operation,
                prompt,
                actionType,
                selectionInfo,
                ommlFormulaEnabled
            );

            if (dataCheckMode) {
                operation = normalizeDataCheckOperation(operation, selectionInfo);
            }

            if (operation && operation.action) {
                const effectiveOmmlFormulaEnabled = shouldUseStructuredMathInsertion(
                    operation,
                    prompt,
                    selectionInfo,
                    ommlFormulaEnabled
                );
                const execResult = await DocumentUtils.executeAction(
                    operation.action,
                    operation.params || {},
                    selectionInfo,
                    insertionPreference,
                    effectiveOmmlFormulaEnabled
                );

                if (execResult.success) {
                    const dataCheckDetail = operation.action === 'dataCheck'
                        ? formatDataCheckResult(execResult)
                        : '';
                    const detail = operation.rawResponse ? `\n\nAI 输出：${operation.rawResponse}` : '';
                    showResult(`${dataCheckDetail || `操作执行成功: ${operation.action}`}${detail}`, 'success');
                    resetDataCheckMode();
                } else {
                    showResult(`操作执行失败: ${execResult.error}`, 'error');
                }
            } else if (operation && operation.rawResponse) {
                showResult(`AI 响应: ${operation.rawResponse}`, 'success');
                resetDataCheckMode();
            } else {
                showResult('收到未知响应格式', 'error');
            }
        } catch (error) {
            if (isAbortError(error)) {
                showConnectionStatus('AI 请求已中止', 'success');
                showResult('已中止当前 AI 请求', '');
                return;
            }

            const message = formatExecutionError(error);
            showResult(`执行失败: ${message}`, 'error');
        } finally {
            setCancelableRequestState(false);
            showLoading(false);
        }
    }

    function normalizeOperationForExecution(operation, prompt, actionType, selectionInfo, ommlFormulaEnabled) {
        if (!operation) {
            return operation;
        }

        const nextOperation = {
            ...operation,
            params: { ...(operation.params || {}) }
        };

        if (hasInsertableContent(nextOperation)) {
            return nextOperation;
        }

        const structuredActions = new Set(['format', 'insertToc', 'applyList', 'insertTable', 'dataCheck']);
        if (structuredActions.has(nextOperation.action)) {
            return nextOperation;
        }

        const extractedText = extractInsertableContentFromPrompt(prompt, ommlFormulaEnabled);
        if (ommlFormulaEnabled && extractedText) {
            nextOperation.action = nextOperation.action || 'general';
            nextOperation.params.insertText = extractedText;
            return nextOperation;
        }

        const rawText = normalizeCandidateText(nextOperation.rawResponse);
        if (rawText && !looksLikeModelMetaResponse(rawText)) {
            nextOperation.params.text = rawText;
            return nextOperation;
        }

        if (!extractedText) {
            return nextOperation;
        }

        const replaceSelection = Boolean(
            selectionInfo
            && !selectionInfo.isEmpty
            && (actionType === 'modify' || nextOperation.action === 'modify')
        );

        nextOperation.action = replaceSelection ? 'modify' : (nextOperation.action || 'general');

        if (replaceSelection) {
            nextOperation.params.replaceText = extractedText;
        } else {
            nextOperation.params.insertText = extractedText;
        }

        return nextOperation;
    }

    function normalizeDataCheckOperation(operation, selectionInfo) {
        if (!operation) {
            return operation;
        }

        const originalText = normalizeCandidateText(selectionInfo?.text);
        if (!originalText) {
            return operation;
        }

        const nextOperation = {
            ...operation,
            action: 'dataCheck',
            params: { ...(operation.params || {}) }
        };
        const explicitCorrections = normalizeDataCheckCorrections(
            nextOperation.params.dataCorrections
            || nextOperation.params.corrections
            || nextOperation.params.replacements
        );

        if (explicitCorrections.length) {
            nextOperation.params.dataCorrections = explicitCorrections;
            delete nextOperation.params.replaceText;
            delete nextOperation.params.text;
            delete nextOperation.params.newText;
            delete nextOperation.params.insertText;
            delete nextOperation.params.headingText;
            delete nextOperation.params.headingLevel;
            return nextOperation;
        }

        const candidateText = normalizeCandidateText(
            nextOperation.params.replaceText
            || nextOperation.params.text
            || nextOperation.params.newText
            || nextOperation.params.insertText
            || operation.rawResponse
        );

        if (!candidateText) {
            nextOperation.params.dataCorrections = [];
            delete nextOperation.params.text;
            delete nextOperation.params.newText;
            delete nextOperation.params.insertText;
            delete nextOperation.params.headingText;
            delete nextOperation.params.headingLevel;
            return nextOperation;
        }

        const cleanedCandidate = cleanDataCheckCandidate(candidateText);
        if (!cleanedCandidate || looksLikeModelMetaResponse(cleanedCandidate)) {
            throw new Error('数据校核结果不是可替换文本，已阻止覆盖原文');
        }

        const safeCorrections = buildSafeDataCheckCorrections(originalText, cleanedCandidate);
        nextOperation.params.dataCorrections = safeCorrections;
        delete nextOperation.params.text;
        delete nextOperation.params.newText;
        delete nextOperation.params.insertText;
        delete nextOperation.params.headingText;
        delete nextOperation.params.headingLevel;

        return nextOperation;
    }

    function formatDataCheckResult(execResult = {}) {
        if (execResult.noChanges || execResult.count === 0) {
            return '数据校核完成：未发现需要修改的数据';
        }

        const method = execResult.usedOoxmlPatch ? '，已保留公式结构进行替换' : '';
        const missing = Array.isArray(execResult.missing) && execResult.missing.length
            ? `；未找到：${execResult.missing.slice(0, 3).join('、')}${execResult.missing.length > 3 ? ' 等' : ''}`
            : '';
        return `数据校核完成：已修正 ${execResult.count} 处数据${method}${missing}`;
    }

    function cleanDataCheckCandidate(value) {
        let text = normalizeCandidateText(value)
            .replace(/^```(?:json|text)?\s*/i, '')
            .replace(/```$/i, '')
            .trim();

        const labeledMatch = text.match(/^(?:校核后|修改后|修正后|replaceText|text)\s*[：:]\s*([\s\S]+)$/i);
        if (labeledMatch) {
            text = labeledMatch[1].trim();
        }

        if ((text.startsWith('"') && text.endsWith('"')) || (text.startsWith('“') && text.endsWith('”'))) {
            text = text.slice(1, -1).trim();
        }

        if (window.DocumentUtils?.normalizeMathAwareText) {
            text = DocumentUtils.normalizeMathAwareText(text);
        }

        return text.trim();
    }

    function buildSafeDataCheckCorrections(originalText, candidateText) {
        const original = normalizeCandidateText(originalText);
        const candidate = normalizeCandidateText(candidateText);
        if (!original || !candidate) {
            return [];
        }

        const lengthRatio = candidate.length / Math.max(1, original.length);
        const structureSimilarity = calculateTextSimilarity(
            stripDataCheckTokens(original),
            stripDataCheckTokens(candidate)
        );
        const formulaGrowthIsSuspicious = countFormulaLikeTokens(candidate) > Math.max(2, countFormulaLikeTokens(original) * 1.5 + 1);
        const originalLooksFormula = looksLikeFormulaText(original);
        const candidateIntroducesLatexLayout = /\\(?:frac|sqrt|sum|int|lim|text|mathrm|left|right)\b/.test(candidate)
            && !/\\(?:frac|sqrt|sum|int|lim|text|mathrm|left|right)\b/.test(original);
        const corrections = deriveDataCheckCorrections(original, candidate);

        if (originalLooksFormula && (candidateIntroducesLatexLayout || formulaGrowthIsSuspicious)) {
            if (corrections.length) {
                return corrections;
            }

            throw new Error('数据校核结果尝试重排公式，已阻止替换原文');
        }

        const acceptsWholeCandidate = lengthRatio >= 0.65
            && lengthRatio <= 1.45
            && structureSimilarity >= 0.68
            && !formulaGrowthIsSuspicious;

        if (acceptsWholeCandidate) {
            return corrections;
        }

        if (corrections.length) {
            return corrections;
        }

        throw new Error('数据校核结果改动过大，已阻止替换原文；请缩小选区或重新发送');
    }

    function stripDataCheckTokens(value) {
        return normalizeCandidateText(value)
            .replace(/(\$\$[\s\S]+?\$\$|\$[^$\n]+\$|\\frac\{[^{}]*\}\{[^{}]*\}|\\sqrt(?:\[[^\]]+\])?\{[^{}]*\})/g, '□')
            .replace(/[-+]?\d+(?:\.\d+)?(?:[eE][-+]?\d+)?(?:%|‰)?/g, '□')
            .replace(/[A-Za-zΑ-ω][A-Za-z0-9_{}\\,]*(?:\^\{?[-+A-Za-z0-9]+\}?|_\{?[^{}]+\}?)+/g, '□')
            .replace(/\s+/g, '')
            .trim();
    }

    function calculateTextSimilarity(left, right) {
        const a = normalizeCandidateText(left);
        const b = normalizeCandidateText(right);
        if (!a && !b) {
            return 1;
        }

        if (!a || !b) {
            return 0;
        }

        const maxLength = Math.max(a.length, b.length);
        return (maxLength - levenshteinDistance(a, b)) / maxLength;
    }

    function levenshteinDistance(left, right) {
        const previous = Array.from({ length: right.length + 1 }, (_, index) => index);
        const current = Array(right.length + 1).fill(0);

        for (let i = 1; i <= left.length; i += 1) {
            current[0] = i;
            for (let j = 1; j <= right.length; j += 1) {
                const cost = left[i - 1] === right[j - 1] ? 0 : 1;
                current[j] = Math.min(
                    current[j - 1] + 1,
                    previous[j] + 1,
                    previous[j - 1] + cost
                );
            }
            previous.splice(0, previous.length, ...current);
        }

        return previous[right.length];
    }

    function deriveDataCheckCorrections(originalText, candidateText) {
        const originalTokens = extractDataCheckTokens(originalText);
        const candidateTokens = extractDataCheckTokens(candidateText);
        if (!originalTokens.length || originalTokens.length !== candidateTokens.length) {
            return [];
        }

        return normalizeDataCheckCorrections(
            originalTokens.map((token, index) => ({
                findText: token.value,
                replaceText: candidateTokens[index].value
            }))
        );
    }

    function normalizeDataCheckCorrections(corrections = []) {
        if (!Array.isArray(corrections)) {
            return [];
        }

        const seen = new Set();
        return corrections
            .map((correction) => ({
                findText: normalizeCandidateText(correction.findText || correction.oldText || correction.from),
                replaceText: normalizeCandidateText(correction.replaceText || correction.newText || correction.to)
            }))
            .filter((correction) => {
                if (!correction.findText || !correction.replaceText || correction.findText === correction.replaceText) {
                    return false;
                }

                if (isUnitOnlyDataCorrection(correction.findText, correction.replaceText)) {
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

    function isUnitOnlyDataCorrection(findText, replaceText) {
        return isUnitLikeCorrectionText(findText) && isUnitLikeCorrectionText(replaceText);
    }

    function isUnitLikeCorrectionText(value) {
        const text = normalizeCandidateText(value);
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

    function extractDataCheckTokens(value) {
        const text = normalizeCandidateText(value);
        const tokenPattern = /(\$\$[\s\S]+?\$\$|\$[^$\n]+\$|\\frac\{[^{}]*\}\{[^{}]*\}|\\sqrt(?:\[[^\]]+\])?\{[^{}]*\}|[-+]?\d+(?:\.\d+)?(?:[eE][-+]?\d+)?(?:%|‰)?|[A-Za-zΑ-ω][A-Za-z0-9_{}\\,]*(?:\^\{?[-+A-Za-z0-9]+\}?|_\{?[^{}]+\}?)+|[A-Za-zΑ-ω%‰°℃℉μµΩ]+(?:\^?\d+)?(?:\/[A-Za-zΑ-ω0-9^_{}·.()]+)+)/g;
        return Array.from(text.matchAll(tokenPattern), (match) => ({
            value: match[0],
            index: match.index
        }));
    }

    function countFormulaLikeTokens(value) {
        const text = normalizeCandidateText(value);
        return (text.match(/(\$\$[\s\S]+?\$\$|\$[^$\n]+\$|\\frac|\\sqrt|\\sum|\\int|\\lim|[=_^])/g) || []).length;
    }

    function hasInsertableContent(operation) {
        const params = operation?.params || {};
        return Boolean(
            normalizeCandidateText(params.replaceText)
            || normalizeCandidateText(params.insertText)
            || normalizeCandidateText(params.text)
            || normalizeCandidateText(params.newText)
            || normalizeCandidateText(params.instruction)
        );
    }

    function extractInsertableContentFromPrompt(prompt, ommlFormulaEnabled) {
        const source = normalizeCandidateText(prompt);
        if (!source) {
            return '';
        }

        const quotedMatch = source.match(/[“"]([^"”]+)[”"]\s*$/);
        if (quotedMatch && normalizeCandidateText(quotedMatch[1])) {
            return quotedMatch[1].trim();
        }

        const explicitContentMatch = source.match(/(?:插入|写入|输入|添加|生成|改成|替换为)(?:一个|一段|如下)?(?:公式|文本|内容)?[：:]\s*([\s\S]+)$/);
        if (explicitContentMatch && normalizeCandidateText(explicitContentMatch[1])) {
            return explicitContentMatch[1].trim();
        }

        if (ommlFormulaEnabled) {
            const explicitFormulaMatches = source.match(/(\$\$[\s\S]+?\$\$|\$[^$\n]+\$|\\\([\s\S]+?\\\)|\\\[[\s\S]+?\\\])/g);
            if (explicitFormulaMatches?.length) {
                return explicitFormulaMatches.join(' ');
            }

            const formulaReplaceMatch = source.match(/(?:把|将)?(?:公式|表达式)\s*(?:改成|改为|写成|替换为|替换成)\s*(.+)$/);
            if (formulaReplaceMatch && looksLikeFormulaText(formulaReplaceMatch[1])) {
                return formulaReplaceMatch[1].trim();
            }

            const formulaTailMatch = source.match(/(?:公式|表达式|equation|formula)[：:\s]+(.+)$/i);
            if (formulaTailMatch && looksLikeFormulaText(formulaTailMatch[1])) {
                return formulaTailMatch[1].trim();
            }

            const normalizedPrompt = source
                .replace(/^(请|帮我|麻烦|把|将|给我)\s*/g, '')
                .replace(/^(插入|写入|输入|添加|生成)\s*/g, '')
                .trim();

            if (looksLikeFormulaText(normalizedPrompt)) {
                return normalizedPrompt;
            }
        }

        return '';
    }

    function looksLikeFormulaText(value) {
        const text = normalizeCandidateText(value);
        if (!text) {
            return false;
        }

        return /[=_^\\]/.test(text)
            || /\b\d+\s*\/\s*\d+\b/.test(text)
            || /[A-Za-z]\d/.test(text)
            || /\d[A-Za-z]/.test(text)
            || /[A-Za-z]\s*=\s*[-+*/\dA-Za-z(]/.test(text);
    }

    function isDataCheckPrompt(value) {
        const text = normalizeCandidateText(value);
        return /数据校核|校核当前选区|参数、数据|公式与计算结果|计算结果.*前文|以前文内容为准/.test(text);
    }

    function normalizeCandidateText(value) {
        return typeof value === 'string' ? value.trim() : '';
    }

    function looksLikeModelMetaResponse(value) {
        const text = normalizeCandidateText(value);
        if (!text) {
            return false;
        }

        if (/<\/?think>/i.test(text)
            || /由于用户|应该按照|不添加标题|插入样式偏好|任务类型|请只返回一个 JSON/i.test(text)) {
            return true;
        }

        // Raw JSON response that failed to parse — don't insert as document text
        if (text.startsWith('{') || text.startsWith('```')) {
            return true;
        }

        return false;
    }

    function shouldUseStructuredMathInsertion(operation, prompt, selectionInfo, ommlFormulaEnabled) {
        if (ommlFormulaEnabled) {
            return true;
        }

        const promptText = normalizeCandidateText(prompt);
        const selectionText = normalizeCandidateText(selectionInfo?.text);
        const params = operation?.params || {};
        const operationTexts = [
            params.replaceText,
            params.insertText,
            params.text,
            params.newText,
            params.instruction,
            operation?.rawResponse
        ]
            .map((value) => normalizeCandidateText(value))
            .filter(Boolean);

        if (operationTexts.some((value) => looksLikeFormulaText(value) || /\\[A-Za-z]+/.test(value))) {
            return true;
        }

        if (/数据校核|校核|公式|方程|计算结果|上下标/i.test(promptText) && looksLikeFormulaText(selectionText)) {
            return true;
        }

        return false;
    }

    function loadSavedState() {
        const config = apiHandler.loadConfig();
        const activeProfileId = apiHandler.getActiveProfileId();

        renderSavedProfiles(activeProfileId);
        fillConfigForm(config, activeProfileId);
        loadContextState();
        loadOmmlFormulaState();
        setInsertionPreference(loadInsertionPreference());
        updateContextUI();
        updateOmmlFormulaUI();
        updateSelectionUI(currentSelectionInfo);
        showResult('等待操作...', '');
    }

    function loadContextState() {
        try {
            const rawState = localStorage.getItem(contextStateStorageKey);
            if (!rawState) {
                contextEnabled = true;
                contextReferenceMode = 'previous';
                selectedContextIds = new Set();
                persistContextState();
                return;
            }

            const saved = JSON.parse(rawState || '{}');
            contextEnabled = saved.enabled === undefined ? true : Boolean(saved.enabled);
            contextReferenceMode = normalizeContextReferenceMode(saved.referenceMode || 'previous');
            selectedContextIds = new Set(Array.isArray(saved.selectedIds) ? saved.selectedIds : []);
        } catch {
            contextEnabled = true;
            contextReferenceMode = 'previous';
            selectedContextIds = new Set();
        }
    }

    function persistContextState() {
        localStorage.setItem(contextStateStorageKey, JSON.stringify({
            enabled: contextEnabled,
            referenceMode: contextReferenceMode,
            selectedIds: Array.from(selectedContextIds)
        }));
    }

    function loadOmmlFormulaState() {
        ommlFormulaEnabled = localStorage.getItem(ommlFormulaStorageKey) === 'true';
    }

    function persistOmmlFormulaState() {
        localStorage.setItem(ommlFormulaStorageKey, String(ommlFormulaEnabled));
    }

    function setOmmlFormulaEnabled(value) {
        ommlFormulaEnabled = Boolean(value);
        persistOmmlFormulaState();
        updateOmmlFormulaUI();
    }

    function updateOmmlFormulaUI() {
        ui.ommlToggleBtn.classList.toggle('is-active', ommlFormulaEnabled);
        ui.ommlToggleBtn.textContent = ommlFormulaEnabled ? 'OMML 公式：开' : 'OMML 公式：关';
        ui.ommlFormulaHint.textContent = ommlFormulaEnabled
            ? '已开启。插入内容里的公式会尽量转成 Word 公式对象；建议把完整公式写成 `$E=mc^2$`、`$x_{i}^{2}$` 这种形式。'
            : '关闭时按普通文本插入；开启后会把 `$...$`、`x^2`、`H_2O` 这类公式片段转成 Word 公式对象。';
    }

    async function toggleContextMode() {
        contextEnabled = !contextEnabled;
        persistContextState();

        if (contextEnabled && !currentDocumentContexts) {
            await loadDocumentContexts();
        }

        if (!contextEnabled) {
            setContextPopover(false);
        }

        updateContextUI();
    }

    async function toggleContextPopover() {
        if (!contextEnabled) {
            return;
        }

        const shouldOpen = ui.contextPopover.classList.contains('hidden');
        if (shouldOpen) {
            await loadDocumentContexts();
        }

        setContextPopover(shouldOpen);
    }

    function setContextPopover(show) {
        ui.contextPopover.classList.toggle('hidden', !show);
    }

    function toggleFormulaToolsPopover() {
        ui.formulaToolsPopover.classList.toggle('hidden');
        if (!ui.formulaToolsPopover.classList.contains('hidden')) {
            ui.formulaToolsStatus.classList.add('hidden');
        }
    }

    async function executeFormulaBeautify() {
        showLoading(true);

        try {
            let originalText = '';

            await Word.run(async (context) => {
                const selection = context.document.getSelection();
                selection.load('text');
                await context.sync();
                originalText = selection.text;
            });

            if (!originalText || !originalText.trim()) {
                throw new Error('请先在文档中选中包含公式的文本');
            }

            syncCurrentConfigFromForm();
            const config = collectConfigFromForm();
            const errorMessage = validateConfig(config);
            if (errorMessage) {
                throw new Error(errorMessage);
            }

            const prompt = [
                '请对以下文本进行"公式美化"，修正所有公式的格式问题。',
                '',
                '严格规则：',
                '1. 物理单位组合中的除号一律用斜杠 /，严禁用 \\frac。物理单位指：m、s、kg、W、Pa、mol、L、h、d、℃、mg、mL、km、N、J、V、A 等计量标准及其幂次组合。',
                '   错误：$\\frac{m}{s}$ $\\frac{kg}{m^3}$ $\\frac{mg}{L}$',
                '   正确：$m/s$ $kg/m^3$ $mg/L$ $W/(m^2·℃)$',
                '2. 数学分数（分子分母为代数表达式或数字算式）保留 \\frac{}{}，不要改成斜杠。',
                '   正确保留：$\\frac{a}{b}$ $\\frac{Q}{V}$ $\\frac{2500 \\times 135}{280}$',
                '3. 公式以外的文字内容一字不改，只修正 $...$ 和 $$...$$ 内的公式格式。',
                '4. 将美化后的完整文本放入 replaceText。',
                '',
                '待美化的文本：',
                originalText
            ].join('\n');

            activeRequestController = new AbortController();
            setCancelableRequestState(true);

            const operation = await apiHandler.sendMessage(prompt, {
                actionType: 'modify',
                context: {
                    selectedText: originalText,
                    hasSelection: true,
                    ommlFormulaEnabled: true
                },
                config,
                signal: activeRequestController.signal
            });

            setCancelableRequestState(false);

            const normalized = normalizeOperationForExecution(
                operation,
                prompt,
                'modify',
                { text: originalText, isEmpty: false },
                true
            );

            if (!hasInsertableContent(normalized)) {
                throw new Error('AI 未能返回有效的美化结果');
            }

            const execResult = await DocumentUtils.executeAction(
                normalized.action,
                normalized.params || {},
                { text: originalText, isEmpty: false },
                'body',
                true
            );

            if (!execResult.success) {
                throw new Error(execResult.error || '替换失败');
            }

            ui.formulaToolsStatus.textContent = '公式美化完成，AI 已修正选区公式格式。';
            ui.formulaToolsStatus.classList.remove('hidden', 'error');
            ui.formulaToolsStatus.classList.add('success');
        } catch (error) {
            ui.formulaToolsStatus.textContent = `处理失败: ${error.message}`;
            ui.formulaToolsStatus.classList.remove('hidden', 'success');
            ui.formulaToolsStatus.classList.add('error');
            throw error;
        } finally {
            showLoading(false);
            setCancelableRequestState(false);
        }
    }

    async function executeFormulaAnnotation() {
        showLoading(true);

        try {
            const selectionInfo = await DocumentUtils.getSelectionInfo();
            currentSelectionInfo = selectionInfo;
            updateSelectionUI(selectionInfo);

            if (!selectionInfo || selectionInfo.isEmpty) {
                throw new Error('请先选中包含公式的内容');
            }

            syncCurrentConfigFromForm();
            const config = collectConfigFromForm();
            const errorMessage = validateConfig(config);
            if (errorMessage) {
                throw new Error(errorMessage);
            }

            const referenceContext = contextEnabled
                ? await buildDocumentReferenceContext()
                : {};
            const prompt = [
                '请为当前选区内的公式生成变量注释。',
                '',
                '严格输出要求：',
                '1. 只输出注释正文，不要解释、不要 Markdown、不要 JSON。',
                '2. 第一行必须是：式中：',
                '3. 之后每行格式必须是：符号-名称，单位，取值前加“取”字（带单位），例如 Q_{avg}-平均流量，m^3/d，取20000m^3/d',
                '4. 除“式中：”外，后续每一行都会被转换为独立 Word 公式对象；请使用适合公式解析的线性写法。',
                '5. 上下标必须用 ^ / _ 表示，多字符上下标写成 ^{...} / _{...}，例如 Q_{avg}、V_{单,eff}、q_{max}。',
                '6. 只注释公式中出现的主要参数、变量和计算结果；不要注释普通文字。',
                '7. 名称、单位、取值优先从选区和参考上下文推断；取值前必须加“取”字；无法确定时写“待确认”，不要编造。',
                '8. 符号保留原公式含义，例如 Q_{avg}、V_{单,eff}、HRT、q_{max}。',
                '',
                '当前选区：',
                selectionInfo.text
            ].join('\n');

            activeRequestController = new AbortController();
            setCancelableRequestState(true);

            const operation = await apiHandler.sendMessage(prompt, {
                actionType: 'general',
                context: {
                    selectedText: selectionInfo.text,
                    hasSelection: true,
                    insertionPreference: 'body',
                    ommlFormulaEnabled: false,
                    ...referenceContext
                },
                config,
                signal: activeRequestController.signal
            });

            setCancelableRequestState(false);

            const annotationText = normalizeFormulaAnnotationText(extractTextFromOperation(operation));
            if (!annotationText) {
                throw new Error('AI 未返回有效的公式注释');
            }

            const execResult = await DocumentUtils.insertFormulaAnnotation(annotationText);

            if (!execResult.success) {
                throw new Error(execResult.error || '插入注释失败');
            }

            ui.formulaToolsStatus.textContent = '公式注释已插入到当前选区下方。';
            ui.formulaToolsStatus.classList.remove('hidden', 'error');
            ui.formulaToolsStatus.classList.add('success');
        } catch (error) {
            ui.formulaToolsStatus.textContent = `生成注释失败: ${error.message}`;
            ui.formulaToolsStatus.classList.remove('hidden', 'success');
            ui.formulaToolsStatus.classList.add('error');
            throw error;
        } finally {
            showLoading(false);
            setCancelableRequestState(false);
        }
    }

    function extractTextFromOperation(operation = {}) {
        const params = operation.params || {};
        return normalizeCandidateText(
            params.insertText
            || params.text
            || params.replaceText
            || params.newText
            || operation.rawResponse
        );
    }

    function normalizeFormulaAnnotationText(value) {
        let text = normalizeCandidateText(value)
            .replace(/^```(?:text|markdown)?\s*/i, '')
            .replace(/```$/i, '')
            .trim();

        if (!text) {
            return '';
        }

        text = text
            .split('\n')
            .map((line) => line.trim())
            .filter(Boolean)
            .join('\n');

        if (!/^式中[：:]/.test(text)) {
            text = `式中：\n${text}`;
        } else {
            text = text.replace(/^式中:/, '式中：');
        }

        return text;
    }

    async function loadDocumentContexts(force = false) {
        if (currentDocumentContexts && !force) {
            renderContextSections();
            updateContextUI();
            return currentDocumentContexts;
        }

        ui.contextSectionsStatus.textContent = '正在读取文档章节...';
        ui.contextSectionsStatus.className = 'context-sections-status';

        try {
            currentDocumentContexts = await DocumentUtils.getDocumentContextData();
            selectedContextIds = new Set(
                Array.from(selectedContextIds).filter((id) =>
                    currentDocumentContexts.sections.some((section) => section.id === id)
                )
            );
            persistContextState();
            renderContextSections();
            updateContextUI();
            return currentDocumentContexts;
        } catch (error) {
            ui.contextSectionsStatus.textContent = `读取上下文失败：${error.message}`;
            ui.contextSectionsStatus.className = 'context-sections-status error';
            throw error;
        }
    }

    function renderContextSections() {
        const sections = currentDocumentContexts?.sections || [];
        ui.contextSectionsList.innerHTML = '';

        if (!sections.length) {
            const emptyState = document.createElement('div');
            emptyState.className = 'context-empty-state';
            emptyState.textContent = '当前文档未检测到标题章节。保持不勾选时，将默认参考全文。';
            ui.contextSectionsList.appendChild(emptyState);
            ui.contextSectionsStatus.textContent = '未检测到可勾选的标题章节';
            ui.contextSectionsStatus.className = 'context-sections-status';
            return;
        }

        sections.forEach((section) => {
            const item = document.createElement('label');
            item.className = 'context-section-item';
            item.style.marginLeft = `${Math.max(0, section.level - 1) * 10}px`;

            const checkbox = document.createElement('input');
            checkbox.type = 'checkbox';
            checkbox.dataset.sectionId = section.id;
            checkbox.checked = selectedContextIds.has(section.id);

            const copy = document.createElement('div');
            copy.className = 'context-section-copy';

            const title = document.createElement('div');
            title.className = 'context-section-title';
            title.textContent = `${section.level}级标题 · ${section.title}`;

            const meta = document.createElement('div');
            meta.className = 'context-section-meta';
            meta.textContent = `${section.paragraphCount} 段内容`;

            copy.appendChild(title);
            copy.appendChild(meta);
            item.appendChild(checkbox);
            item.appendChild(copy);
            ui.contextSectionsList.appendChild(item);
        });

        ui.contextSectionsStatus.textContent = `已读取 ${sections.length} 个标题章节`;
        ui.contextSectionsStatus.className = 'context-sections-status';
    }

    async function buildDocumentReferenceContext() {
        if (contextReferenceMode === 'previous' && selectedContextIds.size === 0) {
            const selectionContext = await DocumentUtils.getSelectionReferenceContext();
            const contextParts = [];

            if (selectionContext.previousText) {
                contextParts.push(`【前文参考（优先）】\n${selectionContext.previousText}`);
            }

            if (selectionContext.nextText) {
                contextParts.push(`【后文参考】\n${selectionContext.nextText}`);
            }

            const rawContext = contextParts.join('\n\n').trim();
            if (!rawContext) {
                return {};
            }

            const isTruncated = rawContext.length > maxContextChars;
            const documentContext = isTruncated
                ? `${rawContext.slice(0, maxContextChars)}\n\n[上下文内容过长，已截断]`
                : rawContext;

            return {
                documentContext,
                documentContextLabel: selectionContext.nextText ? '选区前后文（以前文为主）' : '选区前文',
                documentContextSelectionTitles: [],
                documentContextTruncated: isTruncated
            };
        }

        const contexts = await loadDocumentContexts();
        const selectedSections = contexts.sections.filter((section) => selectedContextIds.has(section.id));
        const useFullDocument = selectedSections.length === 0;
        const rawContext = useFullDocument
            ? contexts.fullText
            : selectedSections
                .map((section) => `【${section.title}】\n${section.text}`)
                .join('\n\n');

        const trimmedContext = rawContext.trim();
        if (!trimmedContext) {
            return {};
        }

        const isTruncated = trimmedContext.length > maxContextChars;
        const documentContext = isTruncated
            ? `${trimmedContext.slice(0, maxContextChars)}\n\n[上下文内容过长，已截断]`
            : trimmedContext;

        return {
            documentContext,
            documentContextLabel: useFullDocument ? '全文' : `已选 ${selectedSections.length} 个章节`,
            documentContextSelectionTitles: selectedSections.map((section) => section.title),
            documentContextTruncated: isTruncated
        };
    }

    function updateContextUI() {
        const selectedSections = currentDocumentContexts?.sections?.filter((section) => selectedContextIds.has(section.id)) || [];
        const hasHeadings = Boolean(currentDocumentContexts?.sections?.length);
        const usesPreviousContext = contextReferenceMode === 'previous';
        const summaryText = !contextEnabled
            ? '未启用上下文'
            : selectedSections.length
                ? `当前参考 ${selectedSections.length} 个章节：${selectedSections.slice(0, 2).map((section) => section.title).join('、')}${selectedSections.length > 2 ? ' 等' : ''}`
                : usesPreviousContext
                    ? '当前默认参考选区前后文，且以前文为主'
                    : hasHeadings
                        ? '当前默认参考全文'
                        : '未检测到标题，当前默认参考全文';

        ui.contextToggleBtn.classList.toggle('is-active', contextEnabled);
        ui.contextToggleBtn.textContent = contextEnabled ? '上下文：开' : '上下文：关';
        ui.contextControls.classList.toggle('hidden', !contextEnabled);
        ui.contextSummary.textContent = summaryText;
        ui.contextPickerBtn.textContent = selectedSections.length
            ? `上下文：已选 ${selectedSections.length} 章`
            : usesPreviousContext
                ? '上下文：前文'
                : '上下文：全文';
        ui.contextPopoverHint.textContent = hasHeadings
            ? `按标题勾选章节；如果不勾选，默认参考${usesPreviousContext ? '选区前后文，且以前文为主' : '全文'}。`
            : `当前文档未检测到标题；不勾选时会默认参考${usesPreviousContext ? '选区前后文，且以前文为主' : '全文'}。`;
        ui.previousContextBtn.classList.toggle('is-active', usesPreviousContext);
        ui.clearContextSelectionBtn.classList.toggle('is-active', !usesPreviousContext && selectedSections.length === 0);
        ui.clearContextSelectionBtn.textContent = usesPreviousContext ? '默认前文' : '默认全文';
        updateSelectionModeHint();
    }

    function updateSelectionModeHint() {
        if (contextEnabled && contextReferenceMode === 'previous') {
            ui.selectionModeHint.textContent = ui.useSelectionCheckbox.checked
                ? '当前会读取选区，并按选区前后文进行数据校核；默认以前文内容为准。'
                : '当前上下文模式依赖选区前后文；发送时仍会尝试读取当前选区作为校核目标。';
            return;
        }

        ui.selectionModeHint.textContent = ui.useSelectionCheckbox.checked
            ? '勾选时会优先对当前选中的内容执行修改或格式调整。'
            : '关闭后，文本插入会在当前光标处执行；查找替换会在全文中搜索目标文本。';
    }

    function resetDataCheckMode() {
        contextEnabled = true;
        contextReferenceMode = 'previous';
        persistContextState();
        updateContextUI();
        updateSelectionModeHint();
    }

    function normalizeContextReferenceMode(value) {
        return value === 'previous' ? 'previous' : 'document';
    }

    function loadInsertionPreference() {
        const saved = localStorage.getItem(insertionPreferenceStorageKey) || '';
        return normalizeInsertionPreference(saved);
    }

    function persistInsertionPreference(value) {
        localStorage.setItem(insertionPreferenceStorageKey, value);
    }

    function normalizeInsertionPreference(value) {
        if (/^heading[1-6]$/.test(value)) {
            return value;
        }

        return 'body';
    }

    function getInsertionPreference() {
        return currentInsertionPreference;
    }

    function setInsertionPreference(value) {
        currentInsertionPreference = normalizeInsertionPreference(value);
        persistInsertionPreference(currentInsertionPreference);
        updateInsertionPreferenceUI(currentInsertionPreference);
    }

    function updateInsertionPreferenceUI(value) {
        const isHeadingMode = value.startsWith('heading');
        const headingLevel = isHeadingMode ? parseInt(value.replace('heading', ''), 10) : 0;

        ui.insertModeBodyBtn.classList.toggle('is-active', !isHeadingMode);
        ui.insertModeHeadingBtn.classList.toggle('is-active', isHeadingMode);
        ui.headingLevelPanel.classList.toggle('hidden', !isHeadingMode);

        ui.headingLevelButtons.forEach((button) => {
            const level = parseInt(button.dataset.headingLevel, 10);
            button.classList.toggle('is-active', isHeadingMode && level === headingLevel);
        });

        ui.insertionStyleHint.textContent = isHeadingMode
            ? `当前会先插入一个 ${headingLevel} 级标题，再插入正文或表格内容。`
            : '当前会按正文样式插入新内容。';
    }

    function showLoading(show) {
        ui.loadingOverlay.classList.toggle('hidden', !show);
        ui.sendBtn.disabled = show;
        ui.testConnectionBtn.disabled = show;
        ui.saveConfigBtn.disabled = show;
        ui.clearBtn.disabled = show;
        ui.contextToggleBtn.disabled = show;
        ui.ommlToggleBtn.disabled = show;
        ui.formulaToolsBtn.disabled = show;
        ui.formulaBeautifyBtn.disabled = show;
        ui.contextPickerBtn.disabled = show;
        ui.refreshContextBtn.disabled = show;
        ui.clearContextSelectionBtn.disabled = show;
        ui.closeContextPopoverBtn.disabled = show;
        ui.insertModeBodyBtn.disabled = show;
        ui.insertModeHeadingBtn.disabled = show;
        ui.headingLevelButtons.forEach((button) => {
            button.disabled = show;
        });
    }

    function showConnectionStatus(message, type) {
        ui.connectionStatus.textContent = message;
        ui.connectionStatus.className = `status-message ${type}`;

        setTimeout(() => {
            ui.connectionStatus.className = 'status-message';
        }, 3000);
    }

    function showResult(message, type = '') {
        ui.resultDisplay.textContent = message;
        ui.resultDisplay.className = `result-box ${type}`;
        ui.resultMeta.textContent = `${type === 'error' ? '执行异常' : '最近更新'} · ${new Date().toLocaleTimeString('zh-CN', { hour: '2-digit', minute: '2-digit' })}`;
        ui.copyResultBtn.disabled = !message || message === '等待操作...';
    }

    function maskSecret(value) {
        if (!value) {
            return '未填写 Key';
        }

        if (value.length <= 8) {
            return `${value.slice(0, 2)}***${value.slice(-2)}`;
        }

        return `${value.slice(0, 4)}***${value.slice(-4)}`;
    }

    function isValidHttpUrl(value) {
        try {
            const url = new URL(value);
            return url.protocol === 'http:' || url.protocol === 'https:';
        } catch {
            return false;
        }
    }

    function summarizeBaseURL(value) {
        if (!value) {
            return '官方默认 URL';
        }

        try {
            const url = new URL(value);
            const pathname = url.pathname && url.pathname !== '/' ? url.pathname.replace(/\/$/, '') : '';
            return `${url.host}${pathname}`;
        } catch {
            return value;
        }
    }

    function getProviderLabel(provider) {
        return provider === 'anthropic' ? 'Anthropic 兼容' : 'OpenAI 兼容';
    }

    function formatExecutionError(error) {
        const message = error && error.message ? error.message : '未知错误';

        if (message === 'InvalidArgument') {
            return 'Word 返回了参数错误。通常是某个插入或格式操作不被当前光标位置支持，请再试一次，或把光标放到正文空白段落后再执行。';
        }

        return message;
    }

    function setCancelableRequestState(show) {
        const isActive = Boolean(show && activeRequestController);
        ui.cancelRequestBtn.hidden = !isActive;
        ui.cancelRequestBtn.disabled = !isActive;

        if (!show) {
            activeRequestController = null;
        }
    }

    function cancelActiveRequest() {
        if (!activeRequestController) {
            return;
        }

        activeRequestController.abort();
        ui.cancelRequestBtn.disabled = true;
    }

    function isAbortError(error) {
        return Boolean(
            error
            && (
                error.name === 'AbortError'
                || /abort/i.test(error.message || '')
            )
        );
    }
})();
