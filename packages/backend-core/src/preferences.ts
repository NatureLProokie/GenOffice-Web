import { homedir } from 'node:os'
import { join } from 'node:path'
import { isLang } from '@genoffice/i18n'
import { AUTHOR_NAME_KEY, readAuthorNameSetting, sanitizeAuthorName, systemAuthorName } from '@genoffice/electron-utils/author-name'
import { EXCLUDED_FOLDERS_KEY, normalizeExcludedFolders, readExcludedFolders } from '@genoffice/electron-utils/excluded-folders'
import { readDefaultSaveDirSetting, resolveDefaultSaveDir } from '@genoffice/electron-utils/default-save-dir'
import { readLegacyImportPrompt, writeLegacyImportPrompt } from '@genoffice/electron-utils/legacy-import-prefs'
import { readPdfDefaultZoom, sanitizePdfDefaultZoom, writePdfDefaultZoom } from '@genoffice/electron-utils/pdf-zoom-prefs'
import { CSV_IMPORT_LIMIT_CHOICES_MB } from '@genoffice/xlsx-gateway/gateway/csv-limits'
import { normalizeAiPanelPrefs, sameAiPanelPrefs, type AiPanelPrefs } from '@genoffice/ui/ai-panel-prefs'
import {
  defaultMeasurementUnit,
  isMeasurementUnit,
  MEASUREMENT_UNIT_CHANNELS,
  type MeasurementUnitState,
} from '@genoffice/ui/measurement'
import {
  HOME_CHANNELS,
  isUpdateChannel,
  type AuthorNameSetting,
  type AutoSaveDefault,
  type DocTheme,
  type SettingsSnapshot,
  type UiLanguage,
  type UiTheme,
  type UpdateChannel,
} from '@genoffice/api-contract'
import { ANALYTICS_ENABLED_KEY, analyticsEnabledFrom } from './analytics'
import {
  LAST_SESSION_DOCUMENTS_KEY,
  LAST_SESSION_RESTORE_FAILURES_KEY,
  LAST_SESSION_RESTORE_IN_FLIGHT_KEY,
  RESTORE_LAST_SESSION_KEY,
  restoreLastSessionEnabled,
} from './last-session'
import type { BackendCore } from './core'
import { csvImportLimitMb } from './csv-import-limit'
import { readAppSettings, writeAppSetting, writeAppSettings, writeAppSettingThen } from './settings'

export interface PreferenceHooks {
  onLanguageChanged?: (lang: UiLanguage) => void
  onUpdateChannelChanged?: (channel: UpdateChannel) => void
  onAutoUpdateCheckChanged?: (on: boolean) => void
  onSilentInstallUpdateChanged?: (on: boolean) => void
  onThemeChanged?: (theme: UiTheme) => void
  onDocumentThemeChanged?: (theme: DocTheme) => void
  onMeasurementUnitChanged?: (state: MeasurementUnitState) => void
  onAuthorNameChanged?: (effectiveName: string) => void
  onAutoSaveDefaultChanged?: (state: AutoSaveDefault) => void
  onCsvImportLimitChanged?: (mb: number) => void
  onExcludedFoldersChanged?: (folders: string[]) => void
  onRestoreLastSessionChanged?: (on: boolean) => void
  onTabSleepChanged?: (on: boolean) => void
  onStayOnHomeChanged?: (on: boolean) => void
  onAnalyticsChanged?: (enabled: boolean) => void
  onAiPanelPrefsChanged?: (prefs: AiPanelPrefs) => void
  /** shell's live i18n language (env override / locale fallback when unset) */
  getLanguage?: () => UiLanguage
  /** shell's configured default save folder */
  getDefaultSaveDir?: () => string
  /** fallback folder for standalone use (defaults to ~/Documents/GenOffice) */
  fallbackSaveDir?: string
}

export interface PreferencesDeps {
  settingsPath: string
  hooks?: PreferenceHooks
}

export interface PreferencesService {
  getLanguage(): UiLanguage
  setLanguage(lang: unknown): void
  getUpdateChannel(): UpdateChannel
  setUpdateChannel(channel: unknown): void
  getAutoUpdateCheck(): boolean
  setAutoUpdateCheck(on: unknown): void
  getSilentInstallUpdate(): boolean
  setSilentInstallUpdate(on: unknown): void
  getOnboardingSeen(): boolean
  setOnboardingSeen(): boolean
  getTheme(): UiTheme
  setTheme(theme: unknown): void
  getDocumentTheme(): DocTheme
  setDocumentTheme(theme: unknown): void
  getMeasurementUnit(): MeasurementUnitState
  setMeasurementUnit(unit: unknown): MeasurementUnitState
  getAuthorName(): AuthorNameSetting
  getEffectiveAuthorName(): string
  setAuthorName(raw: unknown): AuthorNameSetting
  getLegacyImportPrompt(): boolean
  setLegacyImportPrompt(prompt: unknown): boolean
  getPdfDefaultZoom(): ReturnType<typeof readPdfDefaultZoom>
  setPdfDefaultZoom(zoom: unknown): ReturnType<typeof readPdfDefaultZoom>
  getAutoSaveDefault(): AutoSaveDefault
  setAutoSaveDefault(on: unknown): void
  getCsvImportLimit(): number
  setCsvImportLimit(mb: unknown): void
  getTabSleepEnabled(): boolean
  setTabSleepEnabled(on: unknown): void
  getStayOnHome(): boolean
  setStayOnHome(on: unknown): void
  getRestoreLastSession(): boolean
  setRestoreLastSession(on: unknown): void
  getExcludedFolders(): string[]
  setExcludedFolders(paths: unknown): string[]
  getAnalyticsEnabled(): boolean
  setAnalyticsEnabled(enabled: unknown): boolean
  getAiPanelPrefs(): AiPanelPrefs
  setAiPanelPrefs(patch: unknown): AiPanelPrefs
  getDefaultSaveDir(): string
  readSettings(): SettingsSnapshot
}

export function createPreferencesService(deps: PreferencesDeps): PreferencesService {
  const { settingsPath, hooks = {} } = deps
  const settings = (): SettingsSnapshot => readAppSettings(settingsPath)

  const getLanguage = (): UiLanguage => {
    if (hooks.getLanguage) return hooks.getLanguage()
    const saved = settings().language
    return isLang(saved) ? (saved as UiLanguage) : 'en'
  }

  const getTheme = (): UiTheme => {
    const saved = settings().theme
    return saved === 'light' || saved === 'dark' ? saved : 'system'
  }

  const getDocumentTheme = (): DocTheme => {
    const saved = settings().documentTheme
    return saved === 'light' || saved === 'dark' ? saved : 'follow'
  }

  const getMeasurementUnit = (): MeasurementUnitState => {
    const saved = settings().measurementUnit
    if (isMeasurementUnit(saved)) return { unit: saved, explicit: true }
    return { unit: defaultMeasurementUnit(getLanguage()), explicit: false }
  }

  const getAuthorName = (): AuthorNameSetting => ({
    value: readAuthorNameSetting(settingsPath),
    fallback: systemAuthorName(),
  })

  const getAutoSaveDefault = (): AutoSaveDefault => {
    const saved = settings()
    const updatedAt = saved.autoSaveDefaultUpdatedAt
    return {
      on: saved.autoSaveDefault === true,
      updatedAt: typeof updatedAt === 'number' && updatedAt > 0 ? updatedAt : 0,
    }
  }

  const getAiPanelPrefs = (): AiPanelPrefs => {
    const saved = settings()
    return normalizeAiPanelPrefs({
      side: saved.aiPanelSide,
      fontSize: saved.aiPanelFontSize,
      customFontSize: saved.aiPanelCustomFontSize,
      spellcheck: saved.aiPanelSpellcheck,
      openInNewDocs: saved.aiPanelOpenInNewDocs,
      showAiSidebar: saved.aiPanelShowAiSidebar,
      showAiAskTrigger: saved.aiPanelShowAskTrigger,
    })
  }

  const getDefaultSaveDir = (): string => {
    if (hooks.getDefaultSaveDir) return hooks.getDefaultSaveDir()
    const fallback = deps.hooks?.fallbackSaveDir ?? join(homedir(), 'Documents', 'GenOffice')
    return resolveDefaultSaveDir(readDefaultSaveDirSetting(settingsPath), fallback)
  }

  return {
    getLanguage,
    setLanguage: (lang) => {
      if (!isLang(lang) || lang === getLanguage()) return
      const value = lang as UiLanguage
      writeAppSettingThen(settingsPath, 'language', value, (persisted) =>
        hooks.onLanguageChanged?.(persisted),
      )
    },
    getUpdateChannel: () => {
      const saved = settings().updateChannel
      return isUpdateChannel(saved) ? saved : 'stable'
    },
    setUpdateChannel: (channel) => {
      if (!isUpdateChannel(channel) || channel === (isUpdateChannel(settings().updateChannel) ? settings().updateChannel : 'stable')) return
      writeAppSetting(settingsPath, 'updateChannel', channel)
      hooks.onUpdateChannelChanged?.(channel)
    },
    getAutoUpdateCheck: () => settings().autoUpdateCheck !== false,
    setAutoUpdateCheck: (on) => {
      if (typeof on !== 'boolean') return
      writeAppSetting(settingsPath, 'autoUpdateCheck', on)
      hooks.onAutoUpdateCheckChanged?.(on)
    },
    getSilentInstallUpdate: () => settings().silentInstallUpdate === true,
    setSilentInstallUpdate: (on) => {
      if (typeof on !== 'boolean') return
      writeAppSetting(settingsPath, 'silentInstallUpdate', on)
      hooks.onSilentInstallUpdateChanged?.(on)
    },
    getOnboardingSeen: () => settings().onboardingSeen === true,
    setOnboardingSeen: () => {
      try {
        writeAppSetting(settingsPath, 'onboardingSeen', true)
        return true
      } catch {
        return false
      }
    },
    getTheme,
    setTheme: (theme) => {
      if (theme !== 'light' && theme !== 'dark' && theme !== 'system') return
      if (theme === getTheme()) return
      writeAppSetting(settingsPath, 'theme', theme)
      hooks.onThemeChanged?.(theme)
    },
    getDocumentTheme,
    setDocumentTheme: (theme) => {
      if (theme !== 'light' && theme !== 'dark' && theme !== 'follow') return
      if (theme === getDocumentTheme()) return
      writeAppSetting(settingsPath, 'documentTheme', theme)
      hooks.onDocumentThemeChanged?.(theme)
    },
    getMeasurementUnit,
    setMeasurementUnit: (unit) => {
      if (unit !== null && !isMeasurementUnit(unit)) return getMeasurementUnit()
      writeAppSetting(settingsPath, 'measurementUnit', unit)
      const state = getMeasurementUnit()
      hooks.onMeasurementUnitChanged?.(state)
      return state
    },
    getAuthorName,
    getEffectiveAuthorName: () => {
      const { value, fallback } = getAuthorName()
      return value || fallback
    },
    setAuthorName: (raw) => {
      const value = sanitizeAuthorName(raw)
      if (value !== readAuthorNameSetting(settingsPath)) {
        writeAppSetting(settingsPath, AUTHOR_NAME_KEY, value)
        const effective = value || systemAuthorName()
        hooks.onAuthorNameChanged?.(effective)
      }
      return getAuthorName()
    },
    getLegacyImportPrompt: () => readLegacyImportPrompt(settingsPath),
    setLegacyImportPrompt: (prompt) => {
      writeLegacyImportPrompt(settingsPath, prompt !== false)
      return readLegacyImportPrompt(settingsPath)
    },
    getPdfDefaultZoom: () => readPdfDefaultZoom(settingsPath),
    setPdfDefaultZoom: (zoom) => {
      writePdfDefaultZoom(settingsPath, sanitizePdfDefaultZoom(zoom))
      return readPdfDefaultZoom(settingsPath)
    },
    getAutoSaveDefault,
    setAutoSaveDefault: (on) => {
      if (typeof on !== 'boolean') return
      if (on === getAutoSaveDefault().on) return
      const next: AutoSaveDefault = { on, updatedAt: Date.now() }
      writeAppSettings(settingsPath, {
        autoSaveDefault: next.on,
        autoSaveDefaultUpdatedAt: next.updatedAt,
      })
      hooks.onAutoSaveDefaultChanged?.(next)
    },
    getCsvImportLimit: () => csvImportLimitMb(settings()),
    setCsvImportLimit: (mb) => {
      if (typeof mb !== 'number' || !Number.isInteger(mb)) return
      if (!CSV_IMPORT_LIMIT_CHOICES_MB.includes(mb as (typeof CSV_IMPORT_LIMIT_CHOICES_MB)[number])) {
        return
      }
      if (mb === csvImportLimitMb(settings())) return
      writeAppSettings(settingsPath, { csvImportLimitMb: mb })
      hooks.onCsvImportLimitChanged?.(mb)
    },
    getTabSleepEnabled: () => settings().tabSleepEnabled !== false,
    setTabSleepEnabled: (on) => {
      if (typeof on !== 'boolean') return
      writeAppSettings(settingsPath, { tabSleepEnabled: on })
      hooks.onTabSleepChanged?.(on)
    },
    getStayOnHome: () => settings().stayOnHomeWhenOpening === true,
    setStayOnHome: (on) => {
      if (typeof on !== 'boolean') return
      writeAppSettings(settingsPath, { stayOnHomeWhenOpening: on })
      hooks.onStayOnHomeChanged?.(on)
    },
    getRestoreLastSession: () => restoreLastSessionEnabled(settings()),
    setRestoreLastSession: (on) => {
      if (typeof on !== 'boolean') return
      writeAppSettings(settingsPath, {
        [RESTORE_LAST_SESSION_KEY]: on,
        ...(on
          ? {}
          : {
              [LAST_SESSION_DOCUMENTS_KEY]: undefined,
              [LAST_SESSION_RESTORE_IN_FLIGHT_KEY]: undefined,
              [LAST_SESSION_RESTORE_FAILURES_KEY]: undefined,
            }),
      })
      hooks.onRestoreLastSessionChanged?.(on)
    },
    getExcludedFolders: () => readExcludedFolders(settings()),
    setExcludedFolders: (paths) => {
      const next = normalizeExcludedFolders(Array.isArray(paths) ? paths : [])
      writeAppSettings(settingsPath, {
        ...(next.length > 0 ? { [EXCLUDED_FOLDERS_KEY]: next } : { [EXCLUDED_FOLDERS_KEY]: undefined }),
      })
      hooks.onExcludedFoldersChanged?.(next)
      return next
    },
    getAnalyticsEnabled: () => analyticsEnabledFrom(settings()),
    setAnalyticsEnabled: (enabled) => {
      if (typeof enabled !== 'boolean') return false
      writeAppSettings(settingsPath, { [ANALYTICS_ENABLED_KEY]: enabled })
      hooks.onAnalyticsChanged?.(enabled)
      return true
    },
    getAiPanelPrefs,
    setAiPanelPrefs: (patch) => {
      const prev = getAiPanelPrefs()
      const raw =
        patch !== null && typeof patch === 'object' ? (patch as Record<string, unknown>) : {}
      const next = normalizeAiPanelPrefs({
        side: raw.side === 'left' || raw.side === 'right' ? raw.side : prev.side,
        fontSize: 'fontSize' in raw ? raw.fontSize : prev.fontSize,
        customFontSize: 'customFontSize' in raw ? raw.customFontSize : prev.customFontSize,
        spellcheck: 'spellcheck' in raw ? raw.spellcheck : prev.spellcheck,
        openInNewDocs: 'openInNewDocs' in raw ? raw.openInNewDocs : prev.openInNewDocs,
        showAiSidebar: 'showAiSidebar' in raw ? raw.showAiSidebar : prev.showAiSidebar,
        showAiAskTrigger: 'showAiAskTrigger' in raw ? raw.showAiAskTrigger : prev.showAiAskTrigger,
      })
      if (sameAiPanelPrefs(next, prev)) return prev
      writeAppSettings(settingsPath, {
        aiPanelSide: next.side,
        aiPanelFontSize: next.fontSize,
        aiPanelCustomFontSize: next.customFontSize,
        aiPanelSpellcheck: next.spellcheck,
        aiPanelOpenInNewDocs: next.openInNewDocs,
        aiPanelShowSidebar: next.showAiSidebar,
        aiPanelShowAskTrigger: next.showAiAskTrigger,
      })
      hooks.onAiPanelPrefsChanged?.(next)
      return next
    },
    getDefaultSaveDir,
    readSettings: settings,
  }
}

/** register every persisted preference channel on the core */
export function registerPreferences(core: BackendCore, service: PreferencesService): void {
  core.register('app:get-language', () => service.getLanguage())
  core.register(HOME_CHANNELS.getLanguage, () => service.getLanguage())
  core.register(HOME_CHANNELS.setLanguage, (lang) => service.setLanguage(lang))
  core.register(HOME_CHANNELS.getUpdateChannel, () => service.getUpdateChannel())
  core.register(HOME_CHANNELS.setUpdateChannel, (channel) => service.setUpdateChannel(channel))
  core.register(HOME_CHANNELS.getAutoUpdateCheck, () => service.getAutoUpdateCheck())
  core.register(HOME_CHANNELS.setAutoUpdateCheck, (on) => service.setAutoUpdateCheck(on))
  core.register(HOME_CHANNELS.getSilentInstallUpdate, () => service.getSilentInstallUpdate())
  core.register(HOME_CHANNELS.setSilentInstallUpdate, (on) => service.setSilentInstallUpdate(on))
  core.register(HOME_CHANNELS.onboardingSeen, () => service.getOnboardingSeen())
  core.register(HOME_CHANNELS.setOnboardingSeen, () => service.setOnboardingSeen())
  core.register(HOME_CHANNELS.getTheme, () => service.getTheme())
  core.register('app:get-theme', () => service.getTheme())
  core.register(HOME_CHANNELS.setTheme, (theme) => service.setTheme(theme))
  core.register(HOME_CHANNELS.getDocumentTheme, () => service.getDocumentTheme())
  core.register('app:get-document-theme', () => service.getDocumentTheme())
  core.register(HOME_CHANNELS.setDocumentTheme, (theme) => service.setDocumentTheme(theme))
  core.register(MEASUREMENT_UNIT_CHANNELS.get, () => service.getMeasurementUnit())
  core.register(MEASUREMENT_UNIT_CHANNELS.set, (unit) => service.setMeasurementUnit(unit))
  core.register(HOME_CHANNELS.getAuthorName, () => service.getAuthorName())
  core.register('app:get-author-name', () => service.getEffectiveAuthorName())
  core.register(HOME_CHANNELS.setAuthorName, (raw) => service.setAuthorName(raw))
  core.register(HOME_CHANNELS.getLegacyImportPrompt, () => service.getLegacyImportPrompt())
  core.register(HOME_CHANNELS.setLegacyImportPrompt, (prompt) =>
    service.setLegacyImportPrompt(prompt),
  )
  core.register(HOME_CHANNELS.getPdfDefaultZoom, () => service.getPdfDefaultZoom())
  core.register(HOME_CHANNELS.setPdfDefaultZoom, (zoom) => service.setPdfDefaultZoom(zoom))
  core.register(HOME_CHANNELS.getAutoSaveDefault, () => service.getAutoSaveDefault())
  core.register('app:get-auto-save-default', () => service.getAutoSaveDefault())
  core.register(HOME_CHANNELS.setAutoSaveDefault, (on) => service.setAutoSaveDefault(on))
  core.register(HOME_CHANNELS.getCsvImportLimit, () => service.getCsvImportLimit())
  core.register('app:get-csv-import-limit', () => service.getCsvImportLimit())
  core.register(HOME_CHANNELS.setCsvImportLimit, (mb) => service.setCsvImportLimit(mb))
  core.register(HOME_CHANNELS.getTabSleepEnabled, () => service.getTabSleepEnabled())
  core.register(HOME_CHANNELS.setTabSleepEnabled, (on) => service.setTabSleepEnabled(on))
  core.register(HOME_CHANNELS.getStayOnHome, () => service.getStayOnHome())
  core.register(HOME_CHANNELS.setStayOnHome, (on) => service.setStayOnHome(on))
  core.register(HOME_CHANNELS.getRestoreLastSession, () => service.getRestoreLastSession())
  core.register(HOME_CHANNELS.setRestoreLastSession, (on) => service.setRestoreLastSession(on))
  core.register(HOME_CHANNELS.getExcludedFolders, () => service.getExcludedFolders())
  core.register(HOME_CHANNELS.setExcludedFolders, (paths) => service.setExcludedFolders(paths))
  core.register(HOME_CHANNELS.getAnalyticsEnabled, () => service.getAnalyticsEnabled())
  core.register(HOME_CHANNELS.setAnalyticsEnabled, (enabled) =>
    service.setAnalyticsEnabled(enabled),
  )
  core.register(HOME_CHANNELS.getAiPanelPrefs, () => service.getAiPanelPrefs())
  core.register('app:get-ai-panel-prefs', () => service.getAiPanelPrefs())
  core.register(HOME_CHANNELS.setAiPanelPrefs, (patch) => service.setAiPanelPrefs(patch))
  core.register('app:set-ai-panel-prefs', (patch) => service.setAiPanelPrefs(patch))
  core.register(HOME_CHANNELS.getDefaultSaveDir, () => service.getDefaultSaveDir())
  }
