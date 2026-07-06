class APIHandler {
    constructor() {
        this.providers = {
            openai: new OpenAIAdapter(),
            anthropic: new AnthropicAdapter()
        };
        this.legacyStorageKey = 'wordai-config';
        this.currentConfigStorageKey = 'wordai-current-config';
        this.profileStorageKey = 'wordai-config-profiles';
        this.activeProfileStorageKey = 'wordai-active-profile-id';

        this.migrateLegacyConfig();
        this.profiles = this.loadProfiles();
        this.config = this.loadCurrentConfig();
        this.currentProvider = this.config.provider || null;
    }

    migrateLegacyConfig() {
        const legacy = localStorage.getItem(this.legacyStorageKey);
        const current = localStorage.getItem(this.currentConfigStorageKey);
        const profiles = localStorage.getItem(this.profileStorageKey);

        if (!legacy) {
            return;
        }

        try {
            const legacyConfig = JSON.parse(legacy);
            if (!current) {
                localStorage.setItem(this.currentConfigStorageKey, JSON.stringify(legacyConfig));
            }

            if (!profiles) {
                const migratedProfile = {
                    id: `cfg_${Date.now()}`,
                    name: legacyConfig.name || this.generateProfileName(legacyConfig),
                    provider: legacyConfig.provider || 'openai',
                    apiKey: (legacyConfig.apiKey || '').trim(),
                    model: (legacyConfig.model || '').trim(),
                    baseURL: (legacyConfig.baseURL || legacyConfig.baseUrl || legacyConfig.apiBaseUrl || legacyConfig.url || '').trim(),
                    createdAt: new Date().toISOString(),
                    updatedAt: new Date().toISOString()
                };

                localStorage.setItem(this.profileStorageKey, JSON.stringify([migratedProfile]));
                localStorage.setItem(this.activeProfileStorageKey, migratedProfile.id);
            }
        } catch {
            localStorage.removeItem(this.legacyStorageKey);
        }
    }

    normalizeConfig(config = {}) {
        return {
            id: config.id || '',
            name: (config.name || '').trim(),
            provider: config.provider || 'openai',
            apiKey: (config.apiKey || '').trim(),
            model: (config.model || '').trim(),
            baseURL: (config.baseURL || config.baseUrl || config.apiBaseUrl || config.url || '').trim()
        };
    }

    loadProfiles() {
        const saved = localStorage.getItem(this.profileStorageKey);
        if (!saved) {
            return [];
        }

        try {
            const parsed = JSON.parse(saved);
            return Array.isArray(parsed)
                ? parsed.map((profile) => ({
                    ...profile,
                    ...this.normalizeConfig(profile)
                }))
                : [];
        } catch {
            return [];
        }
    }

    saveProfiles(profiles) {
        this.profiles = profiles;
        localStorage.setItem(this.profileStorageKey, JSON.stringify(profiles));
    }

    loadCurrentConfig() {
        const saved = localStorage.getItem(this.currentConfigStorageKey);
        if (saved) {
            try {
                return this.normalizeConfig(JSON.parse(saved));
            } catch {
                return {};
            }
        }

        const activeProfile = this.getActiveProfile();
        return activeProfile ? this.normalizeConfig(activeProfile) : {};
    }

    persistCurrentConfig(config) {
        this.config = this.normalizeConfig(config);
        localStorage.setItem(this.currentConfigStorageKey, JSON.stringify(this.config));
        localStorage.setItem(this.legacyStorageKey, JSON.stringify(this.config));
    }

    loadConfig() {
        this.profiles = this.loadProfiles();
        this.config = this.loadCurrentConfig();
        return { ...this.config };
    }

    saveConfig(config) {
        const mergedConfig = this.normalizeConfig({
            ...this.config,
            ...config
        });

        this.currentProvider = mergedConfig.provider || this.currentProvider;
        this.persistCurrentConfig(mergedConfig);
        return { ...this.config };
    }

    getProfiles() {
        this.profiles = this.loadProfiles();
        return [...this.profiles].sort((a, b) => {
            const timeA = new Date(a.updatedAt || 0).getTime();
            const timeB = new Date(b.updatedAt || 0).getTime();
            return timeB - timeA;
        });
    }

    getProfile(id) {
        return this.getProfiles().find((profile) => profile.id === id) || null;
    }

    getActiveProfileId() {
        return localStorage.getItem(this.activeProfileStorageKey) || '';
    }

    getActiveProfile() {
        const activeProfileId = this.getActiveProfileId();
        return activeProfileId ? this.getProfile(activeProfileId) : null;
    }

    saveProfile(profileData) {
        const now = new Date().toISOString();
        const profiles = this.getProfiles();
        const normalized = this.normalizeConfig(profileData);
        const existingProfile = normalized.id ? this.getProfile(normalized.id) : null;
        const profileId = existingProfile?.id || normalized.id || `cfg_${Date.now()}`;

        const profile = {
            id: profileId,
            name: normalized.name || this.generateProfileName(normalized),
            provider: normalized.provider,
            apiKey: normalized.apiKey,
            model: normalized.model,
            baseURL: normalized.baseURL,
            createdAt: existingProfile?.createdAt || now,
            updatedAt: now
        };

        const nextProfiles = existingProfile
            ? profiles.map((item) => item.id === profile.id ? profile : item)
            : [profile, ...profiles];

        this.saveProfiles(nextProfiles);
        localStorage.setItem(this.activeProfileStorageKey, profile.id);
        this.persistCurrentConfig(profile);
        this.currentProvider = profile.provider;

        return profile;
    }

    applyProfile(id) {
        const profile = this.getProfile(id);
        if (!profile) {
            throw new Error('未找到指定配置');
        }

        localStorage.setItem(this.activeProfileStorageKey, id);
        this.persistCurrentConfig(profile);
        this.currentProvider = profile.provider;
        return { ...profile };
    }

    deleteProfile(id) {
        const profiles = this.getProfiles();
        const nextProfiles = profiles.filter((profile) => profile.id !== id);
        this.saveProfiles(nextProfiles);

        const activeProfileId = this.getActiveProfileId();
        if (activeProfileId === id) {
            if (nextProfiles[0]) {
                localStorage.setItem(this.activeProfileStorageKey, nextProfiles[0].id);
                this.persistCurrentConfig(nextProfiles[0]);
                this.currentProvider = nextProfiles[0].provider;
            } else {
                localStorage.removeItem(this.activeProfileStorageKey);
                this.persistCurrentConfig({
                    provider: this.config.provider || 'openai',
                    apiKey: this.config.apiKey || '',
                    model: this.config.model || '',
                    baseURL: this.config.baseURL || '',
                    name: ''
                });
            }
        }
    }

    generateProfileName(config = {}) {
        const providerLabel = config.provider === 'anthropic' ? 'Anthropic 兼容' : 'OpenAI 兼容';
        return `${providerLabel} · ${config.model || '未命名模型'}`;
    }

    setProvider(provider) {
        this.currentProvider = provider;
        this.saveConfig({
            ...this.config,
            provider
        });
    }

    getProvider() {
        return this.currentProvider || this.config.provider || 'openai';
    }

    async testConnection(config) {
        const provider = this.providers[config.provider];
        if (!provider) {
            throw new Error('不支持的 API 提供商');
        }

        try {
            return await provider.testConnection(config);
        } catch (error) {
            const alternateResult = await this.tryAlternateProvider(config, error);
            if (alternateResult) {
                return alternateResult;
            }
            throw error;
        }
    }

    async sendMessage(prompt, options = {}) {
        const { actionType = 'auto', context = {}, config = {}, signal } = options;
        const finalConfig = {
            ...this.config,
            ...config,
            provider: config.provider || this.currentProvider || this.config.provider
        };

        if (!finalConfig.provider) {
            throw new Error('请先配置并保存 API 设置');
        }

        if (!finalConfig.apiKey) {
            throw new Error('请先输入并保存 API Key');
        }

        if (!finalConfig.model) {
            throw new Error('请输入模型名称');
        }

        const provider = this.providers[finalConfig.provider];
        if (!provider) {
            throw new Error('不支持的 API 提供商');
        }

        return provider.sendMessage(prompt, finalConfig, {
            ...context,
            actionType
        }, signal);
    }

    async tryAlternateProvider(config, originalError) {
        if (!this.shouldProbeAlternateProvider(originalError)) {
            return null;
        }

        const alternateProvider = config.provider === 'anthropic' ? 'openai' : 'anthropic';
        const adapter = this.providers[alternateProvider];

        if (!adapter) {
            return null;
        }

        try {
            await adapter.testConnection({
                ...config,
                provider: alternateProvider
            });

            return {
                success: true,
                switchProvider: alternateProvider,
                message: `检测到当前网关更像 ${this.getProviderLabel(alternateProvider)}，建议切换“协议类型”后再使用。`,
                detail: `原始测试失败：${originalError.message}`
            };
        } catch {
            return null;
        }
    }

    shouldProbeAlternateProvider(error) {
        const message = (error && error.message ? error.message : '').toLowerCase();
        return /http 404|http 405|not found|只支持|unsupported|unknown url|invalid url|no route|endpoint/i.test(message);
    }

    getProviderLabel(provider) {
        return provider === 'anthropic' ? 'Anthropic 兼容' : 'OpenAI 兼容';
    }
}

window.APIHandler = APIHandler;
