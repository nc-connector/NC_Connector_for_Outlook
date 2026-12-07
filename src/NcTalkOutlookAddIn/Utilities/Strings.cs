// Copyright (c) 2025 Bastian Kleinschmidt
// Licensed under the GNU Affero General Public License v3.0.
// See LICENSE.txt for details.

using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Reflection;
using System.Text;
using System.Web.Script.Serialization;

namespace NcTalkOutlookAddIn.Utilities
{
        // Localization helper for UI-visible strings.
    //
    // Translations are stored as embedded JSON resources under:
    // - Resources/_locales/<language>/messages.json
    //
    // Supported language codes:
    // - de (default), en, fr, cs, es, hu, it, ja, nl, pl, pt_BR, pt_PT, ru, tr, zh_CN, zh_TW
    internal static class Strings
    {
        private const string DefaultLanguageCode = "de";
        private const string EnglishLanguageCode = "en";

        // Canonical override order keeps "default" first and the explicit locale order stable for UI dropdowns.
        private static readonly string[] SupportedLanguageOverrideValues = new[]
        {
            "en",
            "de",
            "fr",
            "cs",
            "es",
            "hu",
            "it",
            "ja",
            "nl",
            "pl",
            "pt_BR",
            "pt_PT",
            "ru",
            "tr",
            "zh_CN",
            "zh_TW"
        };

        private static readonly string[] SupportedLanguages = BuildSupportedLanguages();
        private static readonly string[] SupportedLanguageOverrides = BuildSupportedLanguageOverrides();

        internal static IReadOnlyList<string> SupportedLanguageCodes
        {
            get { return SupportedLanguages; }
        }

        internal static IReadOnlyList<string> SupportedLanguageOverrideCodes
        {
            get { return SupportedLanguageOverrides; }
        }

        private static readonly HashSet<string> SupportedLanguageSet = new HashSet<string>(SupportedLanguages, StringComparer.OrdinalIgnoreCase);

        private static string[] BuildSupportedLanguages()
        {
            var values = new List<string>();
            values.Add(DefaultLanguageCode);

            for (int i = 0; i < SupportedLanguageOverrideValues.Length; i++)
            {
                string code = SupportedLanguageOverrideValues[i];
                if (!string.Equals(code, DefaultLanguageCode, StringComparison.OrdinalIgnoreCase) &&
                    !values.Contains(code))
                {
                    values.Add(code);
                }
            }
            return values.ToArray();
        }

        private static string[] BuildSupportedLanguageOverrides()
        {
            var values = new List<string>();
            values.Add("default");

            for (int i = 0; i < SupportedLanguageOverrideValues.Length; i++)
            {
                string code = SupportedLanguageOverrideValues[i];
                if (!values.Contains(code))
                {
                    values.Add(code);
                }
            }
            return values.ToArray();
        }

        private static readonly object InitLock = new object();
        private static bool _initialized;
        private static string _preferredUiLanguageCode;
        private static string[] _languageCandidates = new[] { DefaultLanguageCode, EnglishLanguageCode };

        private static readonly object TranslationLock = new object();
        private static readonly Dictionary<string, Dictionary<string, string>> TranslationCache = new Dictionary<string, Dictionary<string, string>>(StringComparer.OrdinalIgnoreCase);

        private sealed class LocaleMessage
        {
            public string message { get; set; }
        }

        private static void EnsureInitialized()
        {
            if (_initialized)
            {
                return;
            }

            lock (InitLock)
            {
                if (_initialized)
                {
                    return;
                }

                _languageCandidates = BuildLanguageCandidates();
                if (DiagnosticsLogger.IsEnabled)
                {
                    DiagnosticsLogger.Log(LogCategories.Core, "UI language candidates: " + string.Join(", ", _languageCandidates));
                }
                _initialized = true;
            }
        }

        private static string[] BuildLanguageCandidates()
        {
            var list = new List<string>();

            if (!string.IsNullOrWhiteSpace(_preferredUiLanguageCode))
            {
                AddLanguageCandidate(list, _preferredUiLanguageCode);
            }

            TryAddCulture(list, () => CultureInfo.CurrentUICulture);
            TryAddCulture(list, () => CultureInfo.CurrentCulture);
            TryAddCulture(list, () => CultureInfo.InstalledUICulture);

            AddLanguageCandidate(list, DefaultLanguageCode);
            AddLanguageCandidate(list, EnglishLanguageCode);

            return list.ToArray();
        }

        private static bool UsesGermanAdminGuide()
        {
            EnsureInitialized();
            return _languageCandidates.Length > 0
                   && string.Equals(_languageCandidates[0], DefaultLanguageCode, StringComparison.OrdinalIgnoreCase);
        }

        internal static void SetPreferredUiLanguage(string languageCode)
        {
            try
            {
                string normalized = NormalizeLanguageCode(languageCode);
                if (string.IsNullOrEmpty(normalized) || !SupportedLanguageSet.Contains(normalized))
                {
                    normalized = null;
                }

                lock (InitLock)
                {
                    _preferredUiLanguageCode = normalized;
                    _initialized = false;
                }
                if (DiagnosticsLogger.IsEnabled && !string.IsNullOrEmpty(normalized))
                {
                    DiagnosticsLogger.Log(LogCategories.Core, "Preferred UI language: " + normalized);
                }
            }
            catch (Exception ex)
            {
                DiagnosticsLogger.LogException(LogCategories.Core, "Strings.SetPreferredUiLanguage failed.", ex);
            }
        }

        private static void TryAddCulture(List<string> list, Func<CultureInfo> provider)
        {
            try
            {
                CultureInfo culture = provider();
                if (culture == null)
                {
                    return;
                }
                string normalized = NormalizeLanguageCode(culture.Name);
                AddLanguageCandidate(list, normalized);
            }
            catch (Exception ex)
            {
                DiagnosticsLogger.LogException(LogCategories.Core, "Strings.TryAddCulture failed.", ex);
            }
        }

        private static void AddLanguageCandidate(List<string> list, string code)
        {
            if (string.IsNullOrWhiteSpace(code))
            {
                return;
            }
            if (!SupportedLanguageSet.Contains(code))
            {
                return;
            }
            if (!list.Contains(code))
            {
                list.Add(code);
            }
        }

        private static string NormalizeLanguageCode(string languageCode)
        {
            if (string.IsNullOrWhiteSpace(languageCode))
            {
                return string.Empty;
            }
            string normalized = languageCode.Trim().Replace('-', '_');
            string[] parts = normalized.Split(new[] { '_' }, StringSplitOptions.RemoveEmptyEntries);
            if (parts.Length == 0)
            {
                return string.Empty;
            }
            string language = parts[0].ToLowerInvariant();

            if (string.Equals(language, "pt", StringComparison.OrdinalIgnoreCase))
            {
                string region = parts.Length > 1 ? parts[1] : "PT";
                region = region.ToUpperInvariant();
                if (string.Equals(region, "BR", StringComparison.OrdinalIgnoreCase))
                {
                    return "pt_BR";
                }
                return "pt_PT";
            }
            if (string.Equals(language, "zh", StringComparison.OrdinalIgnoreCase))
            {
                string second = parts.Length > 1 ? parts[1] : string.Empty;
                string third = parts.Length > 2 ? parts[2] : string.Empty;

                if (!string.IsNullOrEmpty(third) &&
                    (string.Equals(second, "Hans", StringComparison.OrdinalIgnoreCase) ||
                     string.Equals(second, "Hant", StringComparison.OrdinalIgnoreCase)))
                {
                    second = third;
                }
                if (string.Equals(second, "Hans", StringComparison.OrdinalIgnoreCase))
                {
                    second = "CN";
                }
                else if (string.Equals(second, "Hant", StringComparison.OrdinalIgnoreCase))
                {
                    second = "TW";
                }
                if (string.Equals(second, "TW", StringComparison.OrdinalIgnoreCase) ||
                    string.Equals(second, "HK", StringComparison.OrdinalIgnoreCase) ||
                    string.Equals(second, "MO", StringComparison.OrdinalIgnoreCase))
                {
                    return "zh_TW";
                }
                if (string.Equals(second, "CN", StringComparison.OrdinalIgnoreCase) ||
                    string.Equals(second, "SG", StringComparison.OrdinalIgnoreCase))
                {
                    return "zh_CN";
                }
                return "zh_CN";
            }
            return language;
        }

        internal static string NormalizeLanguageOverride(string languageOverride)
        {
            if (string.IsNullOrWhiteSpace(languageOverride))
            {
                return "default";
            }
            string trimmed = languageOverride.Trim();
            string alias = trimmed
                .Replace("_", " ")
                .Replace("-", " ")
                .Trim()
                .ToLowerInvariant();
            if (string.Equals(alias, "default", StringComparison.OrdinalIgnoreCase)
                || string.Equals(alias, "default ui", StringComparison.OrdinalIgnoreCase)
                || string.Equals(alias, "ui default", StringComparison.OrdinalIgnoreCase)
                || string.Equals(alias, "standard", StringComparison.OrdinalIgnoreCase)
                || string.Equals(alias, "standard ui", StringComparison.OrdinalIgnoreCase)
                || string.Equals(alias, "ui", StringComparison.OrdinalIgnoreCase))
            {
                return "default";
            }
            string normalized = NormalizeLanguageCode(trimmed);
            if (string.IsNullOrEmpty(normalized) || !SupportedLanguageSet.Contains(normalized))
            {
                return "default";
            }
            return normalized;
        }

        private static Dictionary<string, string> GetTranslationsForLanguage(string languageCode)
        {
            if (string.IsNullOrEmpty(languageCode))
            {
                return null;
            }

            lock (TranslationLock)
            {
                Dictionary<string, string> cached;
                if (TranslationCache.TryGetValue(languageCode, out cached))
                {
                    return cached;
                }

                Dictionary<string, string> loaded = LoadTranslations(languageCode) ?? new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
                TranslationCache[languageCode] = loaded;
                return loaded;
            }
        }

        private static Dictionary<string, string> LoadTranslations(string languageCode)
        {
            try
            {
                string resourceName = BuildLocaleResourceName(languageCode);
                Assembly assembly = typeof(Strings).Assembly;

                using (Stream stream = assembly.GetManifestResourceStream(resourceName))
                {
                    if (stream == null)
                    {
                        DiagnosticsLogger.Log(LogCategories.Core, "Locale resource not found: " + resourceName);
                        return null;
                    }

                    using (var reader = new StreamReader(stream, Encoding.UTF8, true))
                    {
                        string json = reader.ReadToEnd();
                        var serializer = new JavaScriptSerializer();
                        var parsed = serializer.Deserialize<Dictionary<string, LocaleMessage>>(json);

                        var dictionary = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
                        if (parsed != null)
                        {
                            foreach (var item in parsed)
                            {
                                if (item.Value == null || string.IsNullOrEmpty(item.Value.message))
                                {
                                    continue;
                                }

                                dictionary[item.Key] = ConvertPlaceholders(item.Value.message);
                            }
                        }
                        return dictionary;
                    }
                }
            }
            catch (Exception ex)
            {
                DiagnosticsLogger.LogException(LogCategories.Core, "Failed to load translations for '" + (languageCode ?? string.Empty) + "'.", ex);
                return null;
            }
        }

        private static string BuildLocaleResourceName(string languageCode)
        {
            string assemblyName = typeof(Strings).Assembly.GetName().Name ?? "NcTalkOutlookAddIn";
            return assemblyName + ".Resources._locales." + languageCode + ".messages.json";
        }

        private static string ConvertPlaceholders(string message)
        {
            if (string.IsNullOrEmpty(message))
            {
                return message;
            }

            // WebExtension i18n uses "$1", "$2", ... placeholders. Convert to string.Format placeholders.
            for (int i = 9; i >= 1; i--)
            {
                message = message.Replace(
                    "$" + i.ToString(CultureInfo.InvariantCulture),
                    "{" + (i - 1).ToString(CultureInfo.InvariantCulture) + "}");
            }
            return message;
        }

        private static string Get(string key, string defaultValue)
        {
            try
            {
                EnsureInitialized();

                foreach (string code in _languageCandidates)
                {
                    Dictionary<string, string> dictionary = GetTranslationsForLanguage(code);
                    if (dictionary == null)
                    {
                        continue;
                    }
                    string value;
                    if (dictionary.TryGetValue(key, out value) && !string.IsNullOrEmpty(value))
                    {
                        return value;
                    }
                }
            }
            catch (Exception ex)
            {
                DiagnosticsLogger.LogException(LogCategories.Core, "Strings.Get failed for key '" + (key ?? string.Empty) + "'.", ex);
            }
            return defaultValue;
        }

        internal static string GetInLanguage(string languageOverride, string key, string defaultValue)
        {
            try
            {
                EnsureInitialized();

                string normalized = NormalizeLanguageOverride(languageOverride);
                if (string.IsNullOrEmpty(normalized) || string.Equals(normalized, "default", StringComparison.OrdinalIgnoreCase))
                {
                    return Get(key, defaultValue);
                }
                foreach (string code in new[] { normalized, DefaultLanguageCode, EnglishLanguageCode })
                {
                    Dictionary<string, string> dictionary = GetTranslationsForLanguage(code);
                    if (dictionary == null)
                    {
                        continue;
                    }
                    string value;
                    if (dictionary.TryGetValue(key, out value) && !string.IsNullOrEmpty(value))
                    {
                        return value;
                    }
                }
            }
            catch (Exception ex)
            {
                DiagnosticsLogger.LogException(LogCategories.Core, "Strings.GetInLanguage failed for key '" + (key ?? string.Empty) + "'.", ex);
            }
            return defaultValue;
        }

        private static string BuildTooltip(string title, params string[] lines)
        {
            var parts = new List<string>();
            if (!string.IsNullOrWhiteSpace(title))
            {
                parts.Add(title.Trim());
            }
            if (lines != null)
            {
                foreach (string line in lines)
                {
                    if (!string.IsNullOrWhiteSpace(line))
                    {
                        parts.Add(line.Trim());
                    }
                }
            }
            return string.Join("\n\n", parts.ToArray());
        }

        // Settings UI
        internal static string SettingsFormTitle { get { return Get("options_title", "NC Connector for Outlook - Settings"); } }
        internal static string TabGeneral { get { return Get("options_tab_general", "General"); } }
        internal static string TabIfb { get { return Get("outlook_tab_ifb", "IFB"); } }
        internal static string TabTalkLink { get { return Get("options_tab_talklink", "Talk Link"); } }
        internal static string TabAdvanced { get { return Get("options_tab_advanced", "Advanced"); } }
        internal static string TabDebug { get { return Get("options_tab_debug", "Debug"); } }
        internal static string TabAbout { get { return Get("options_tab_about", "About"); } }
        internal static string TabFileLink { get { return Get("options_tab_sharing", "Sharing"); } }
        internal static string TabSignature { get { return Get("options_tab_signature", "Signature"); } }

        internal static string SettingsTalkDefaultsGroup { get { return Get("options_talk_defaults_heading", "Default settings"); } }
        internal static string SignatureDefaultsHeading { get { return Get("options_signature_defaults_heading", "Email signature"); } }
        internal static string SignatureIdentityHint { get { return Get("options_signature_identity_hint", "The central signature is only applied when the Outlook sender account matches the Nextcloud user email address."); } }
        internal static string SignatureOnComposeLabel { get { return Get("options_signature_on_compose_label", "Add signature when composing"); } }
        internal static string SignatureOnReplyLabel { get { return Get("options_signature_on_reply_label", "Add signature when replying"); } }
        internal static string SignatureOnForwardLabel { get { return Get("options_signature_on_forward_label", "Add signature when forwarding"); } }
        internal static string SignatureBackendInactiveTooltip { get { return Get("options_signature_backend_inactive_tooltip", "Central signature policy is inactive or incomplete."); } }
        internal static string SignatureBackendUpdateRequiredTooltip { get { return Get("options_signature_backend_update_required_tooltip", "Please update the NC Connector backend. This backend version does not support central email signatures yet."); } }
        internal static string LabelServerUrl { get { return Get("options_base_url_label", "Nextcloud URL"); } }
        internal static string TooltipManagedNextcloudUrl { get { return Get("options_managed_nextcloud_url_tooltip", "Nextcloud URL is managed by your organization."); } }
        internal static string LabelUsername { get { return Get("options_user_label", "Username"); } }
        internal static string LabelAppPassword { get { return Get("options_app_pass_label", "App password"); } }
        internal static string GroupAuthentication { get { return Get("options_auth_heading", "Authentication"); } }
        internal static string RadioManual { get { return Get("options_auth_manual", "Manual (enter username + app password)"); } }
        internal static string RadioLoginFlow { get { return Get("options_auth_login", "Login with Nextcloud (fetch app password automatically)"); } }
        internal static string ButtonLoginFlow { get { return Get("options_loginflow_button", "Login with Nextcloud..."); } }
        internal static string ButtonTestConnection { get { return Get("options_test_button", "Test connection"); } }

        internal static string CheckIfbEnabled { get { return Get("outlook_ifb_enabled", "Enable IFB endpoint"); } }
        internal static string LabelIfbDays { get { return Get("outlook_ifb_days_label", "Range (days):"); } }
        internal static string LabelIfbPort { get { return Get("outlook_ifb_port_label", "Local IFB port:"); } }
        internal static string LabelIfbCacheHours { get { return Get("outlook_ifb_cache_hours_label", "Address book cache (hours):"); } }

        internal static string AdvancedShareBlockLangLabel { get { return Get("options_share_block_lang_label", "Language for sharing HTML block"); } }
        internal static string AdvancedEventDescriptionLangLabel { get { return Get("options_event_description_lang_label", "Language for Talk description text"); } }
        internal static string DefaultsSourceLabel { get { return Get("options_defaults_source_label", "Default values source"); } }
        internal static string DefaultsSourceLocal { get { return Get("options_defaults_source_local", "Local settings"); } }
        internal static string DefaultsSourceBackend { get { return Get("options_defaults_source_backend", "NC Connector Backend"); } }
        internal static string DefaultsSourceHelp { get { return Get("options_defaults_source_help", "Choose which source supplies editable defaults. Locked policies still apply."); } }
        internal static string DefaultsSourceManagedTooltip { get { return Get("options_defaults_source_managed_tooltip", "Your administrator controls the default values source."); } }
        internal static string DefaultsSourceTabsTooltip { get { return Get("options_defaults_source_tabs_tooltip", "The backend supplies these defaults. Saved local settings are preserved."); } }
        internal static string DefaultsSourceSeatRequiredTooltip { get { return Get("options_defaults_source_seat_required_tooltip", "Selecting the default values source requires the backend and a valid, active assigned NC Connector Seat."); } }
        internal static string ManagedDefaultsSourceInvalid { get { return Get("managed_defaults_source_invalid", "The centrally configured default values source is invalid. Local defaults apply. Please contact your administrator."); } }
        internal static string ManagedAuthModeInvalid { get { return Get("managed_auth_mode_invalid", "The centrally configured sign-in method is invalid. Login with Nextcloud is selected without starting automatically. Please contact your administrator."); } }
        internal static string AdvancedTlsHeading { get { return Get("options_tls_heading", "Transport security (TLS)"); } }
        internal static string AdvancedTlsUseSystemDefaultLabel { get { return Get("options_tls_use_system_default_label", "Use OS default TLS policy"); } }
        internal static string AdvancedTlsEnable12Label { get { return Get("options_tls_enable_12_label", "Enable TLS 1.2"); } }
        internal static string AdvancedTlsEnable13Label { get { return Get("options_tls_enable_13_label", "Enable TLS 1.3"); } }
        internal static string AdvancedTlsHint { get { return Get("options_tls_hint", "If disabled, NC Connector enforces the selected TLS versions in add-in runtime."); } }
        internal static string AdvancedTlsManagedHint { get { return Get("options_tls_managed_hint", "TLS settings are managed by your organization and cannot be changed here."); } }
        internal static string DebugManagedHint { get { return Get("options_logging_managed_hint", "Logging settings are managed by your organization and cannot be changed here."); } }
        internal static string ManagedIfbPolicyInvalid { get { return Get("managed_ifb_policy_invalid", "A centrally managed IFB setting is invalid. IFB remains disabled. Please contact your administrator."); } }
        internal static string ManagedUpdateNotifyPolicyInvalid { get { return Get("managed_update_notify_policy_invalid", "The centrally configured update notification setting is invalid. Notifications remain off. Please contact your administrator."); } }
        internal static string ManagedLoggingPolicyInvalid { get { return Get("managed_logging_policy_invalid", "A centrally configured logging value is invalid. Invalid values use their defaults: debug logging off, log anonymization on. Please contact your administrator."); } }
        internal static string ManagedTlsPolicyInvalid { get { return Get("managed_tls_policy_invalid", "The centrally configured TLS settings are invalid. Please contact your administrator. NC Connector will not connect to the server with this configuration."); } }
        internal static string TransportTlsApplyFailed { get { return Get("options_tls_apply_failed", "Selected TLS settings could not be applied: {0}"); } }
        internal static string TransportTlsSelectionRequired { get { return Get("options_tls_selection_required", "When OS default TLS policy is disabled, enable at least one TLS version (1.2 or 1.3)."); } }
        internal static string LanguageOverrideDefaultOption { get { return Get("options_lang_default", "Default (UI)"); } }
        internal static string LanguageOverrideCustomOption { get { return Get("options_lang_custom", "Custom (backend template)"); } }
        internal static string UpdateSettingsHeading { get { return Get("options_update_heading", "Updates"); } }
        internal static string UpdateNotifyLabel { get { return Get("options_update_notify_label", "Inform me about new versions"); } }
        internal static string UpdateInstalledVersionFormat { get { return Get("options_update_installed_format", "Installed version: {0}"); } }
        internal static string UpdateLatestVersionFormat { get { return Get("options_update_latest_format", "Latest version: {0}"); } }
        internal static string UpdateLastCheckedFormat { get { return Get("options_update_last_checked_format", "Last check: {0}"); } }
        internal static string UpdateNotChecked { get { return Get("options_update_not_checked", "not checked yet"); } }
        internal static string UpdateCheckNowButton { get { return Get("options_update_check_now", "Check now"); } }
        internal static string UpdateDownloadLink { get { return Get("options_update_download", "GitHub download"); } }
        internal static string UpdateNoDownloadLink { get { return Get("options_update_no_download", "No download available"); } }
        internal static string UpdateChangelogHeading { get { return Get("options_update_changelog_heading", "What is new"); } }
        internal static string UpdateChangelogEmpty { get { return Get("options_update_changelog_empty", "No changelog summary available yet."); } }
        internal static string UpdateCheckRunning { get { return Get("options_update_check_running", "Checking for updates..."); } }
        internal static string UpdateCheckFailedFormat { get { return Get("options_update_check_failed_format", "Update check failed: {0}"); } }
        internal static string UpdateNoUpdateAvailable { get { return Get("options_update_no_update", "You are using the latest version."); } }
        internal static string UpdateAvailableStatusFormat { get { return Get("options_update_available_status_format", "Version {0} is available."); } }
        internal static string UpdateAvailableTitle { get { return Get("options_update_available_title", "NC Connector update available"); } }
        internal static string UpdateAvailableMessageFormat { get { return Get("options_update_available_message_format", "NC Connector {0} is available.\n\n{1}\n\nOpen the GitHub download now?"); } }
        internal static string UpdateChangelogAdded { get { return Get("options_update_changelog_added", "Added"); } }
        internal static string UpdateChangelogChanged { get { return Get("options_update_changelog_changed", "Changed"); } }
        internal static string UpdateChangelogFixed { get { return Get("options_update_changelog_fixed", "Fixed"); } }

        internal static string ButtonSave { get { return Get("options_save_button", "Save"); } }
        internal static string ButtonCancel { get { return Get("ui_button_cancel", "Cancel"); } }
        internal static string SettingsSaveFailed { get { return Get("options_status_save_failed", "Saving failed."); } }

        internal static string DebugCheckbox { get { return Get("outlook_debug_file_label", "Write debug log file"); } }
        internal static string DebugAnonymizeCheckbox { get { return Get("outlook_debug_anonymize_label", "Anonymize logs"); } }
        internal static string DebugPathPrefix { get { return Get("outlook_debug_location_prefix", "Location: "); } }
        internal static string DebugOpenLog { get { return Get("outlook_debug_open_log", "Open log file"); } }
        internal static string DebugLogMissingMessage { get { return Get("outlook_debug_log_missing", "No log file has been created yet."); } }
        internal static string DebugLogOpenErrorMessage { get { return Get("outlook_debug_log_open_error", "Could not open log file."); } }

        internal static string ButtonNext { get { return Get("sharing_button_next", "Next"); } }
        internal static string ButtonBack { get { return Get("sharing_button_back", "Back"); } }

        // Talk wizard
        internal static string TalkFormTitle { get { return Get("talk_button_create_room", "Create Talk room"); } }
        internal static string TalkTitleLabel { get { return Get("ui_create_title_label", "Title"); } }
        internal static string TalkPasswordSetCheck { get { return Get("talk_password_toggle_label", "Set password"); } }
        internal static string TalkPasswordLabel { get { return Get("sharing_password_label", "Password"); } }
        internal static string TalkPasswordGenerate { get { return Get("ui_password_generate_label", "Generate"); } }
        internal static string TalkLobbyCheck { get { return Get("ui_create_lobby_label", "Lobby until start time"); } }
        internal static string TalkSearchCheck { get { return Get("ui_create_listable_label", "Show in search"); } }
        internal static string TalkSettingsGroup { get { return Get("talk_section_settings", "Talk settings"); } }
        internal static string TalkAddUsersCheck { get { return Get("ui_create_add_users_label", "Add users"); } }
        internal static string TalkAddGuestsCheck { get { return Get("ui_create_add_guests_label", "Add guests"); } }
        internal static string TalkRoomGroup { get { return Get("ui_create_roomtype_label", "Room type"); } }
        internal static string TalkEventRadio { get { return Get("ui_create_mode_event", "Event conversation"); } }
        internal static string TalkStandardRadio { get { return Get("ui_create_mode_standard", "Group conversation"); } }
        internal static string TalkDeleteRoomOnEventDeleteCheck { get { return Get("options_talk_delete_room_on_event_delete_label", "Delete Talk room when deleting a saved event"); } }
        internal static string TooltipDeleteRoomOnEventDelete { get { return Get("options_talk_delete_room_on_event_delete_tooltip", "Requires NC Connector Talk metadata and this opt-in. Unsaved appointment cleanup remains active."); } }
        internal static string TalkModeratorGroup { get { return Get("ui_create_moderator_label", "Moderator (optional)"); } }
        internal static string TalkModeratorClear { get { return Get("ui_button_clear", "Clear"); } }
        internal static string TalkModeratorHint { get { return Get("ui_create_moderator_hint", "If provided, moderation is transferred to this user after creation and you leave the room."); } }
        internal static string TalkModeratorHintNoDirectory { get { return Get("outlook_moderator_hint_no_directory", "User directory unavailable. Please enter the username manually."); } }
        internal static string TalkModeratorNoMatches { get { return Get("ui_delegate_status_none_with_email", "No matches."); } }
        internal static string TalkSystemAddressbookRequiredShort { get { return Get("talk_system_addressbook_required_short", "Requires an active Nextcloud system address book."); } }
        internal static string TalkSystemAddressbookRequiredMessage { get { return Get("talk_system_addressbook_required_message", "This feature requires an active Nextcloud system address book."); } }
        internal static string TalkSystemAddressbookInvalidResponse { get { return Get("talk_system_addressbook_invalid_response", "Nextcloud returned an invalid system address book. Please try again or contact your administrator."); } }
        internal static string TalkSystemAddressbookFetchFailed { get { return Get("talk_system_addressbook_fetch_failed", "The Nextcloud system address book could not be loaded. Check your connection and credentials, then try again."); } }
        internal static string TalkSystemAddressbookAdminLinkLabel { get { return Get("talk_system_addressbook_admin_link_label", "Setup guide"); } }
        internal static string TalkSystemAddressbookAdminGuideUrl
        {
            get
            {
                return UsesGermanAdminGuide()
                    ? "https://github.com/nc-connector/NC_Connector_for_Outlook/blob/main/docs/ADMIN.de.md#systemadressbuch"
                    : "https://github.com/nc-connector/NC_Connector_for_Outlook/blob/main/docs/ADMIN.md#system-address-book";
            }
        }
        internal static string PolicyWarningTitle { get { return Get("policy_warning_title", "NC Connector status"); } }
        internal static string PolicyWarningNoSeat { get { return Get("policy_warning_no_seat", "No NC Connector seat is assigned to your account. You can continue to use sharing and Talk with your local settings. Pro features require a seat assigned by your administrator."); } }
        internal static string PolicyWarningLicenseInvalid { get { return Get("policy_warning_license_invalid", "The backend could not confirm permission to use this feature."); } }
        internal static string PolicyWarningSeatSuspended { get { return Get("policy_warning_seat_suspended", "Your NC Connector seat is suspended. Pro features are unavailable."); } }
        internal static string PolicyWarningSeatUnavailable { get { return Get("policy_warning_seat_unavailable", "Your assigned NC Connector seat is currently unavailable."); } }
        internal static string PolicyWarningBackendUnavailable { get { return Get("policy_warning_backend_unavailable", "The Nextcloud backend status could not be retrieved. Please check the connection and try again."); } }
        internal static string PolicyWarningAdminLinkLabel { get { return Get("policy_warning_admin_link_label", "Manage license in backend"); } }
        internal static string PolicyLicenseGraceFormat { get { return Get("policy_license_grace_format", "Your license has expired. Users with an active assigned Seat can continue using Pro features until {0}."); } }
        internal static string PolicyLicenseGrace { get { return Get("policy_license_grace", "Your license has expired. Users with an active assigned Seat can continue using Pro features during the grace period."); } }
        internal static string SendPolicyFailureModeInvalid { get { return Get("send_policy_failure_mode_invalid", "The centrally configured setting ‘SendPolicyFailureMode’ is invalid. ‘failopen’ applies. Please contact your administrator."); } }
        internal static string SendPolicyNextcloudUnavailable { get { return Get("send_policy_nextcloud_unavailable", "Nextcloud is currently unreachable."); } }
        internal static string SendPolicyBackendUnavailable { get { return Get("send_policy_backend_unavailable", "The NC Connector Backend is currently unavailable."); } }
        internal static string SendPolicyAuthenticationRejected { get { return ConnectionAuthRequired; } }
        internal static string SendPolicyRateLimited { get { return ConnectionRateLimited; } }
        internal static string SendPolicyCheckFailed { get { return Get("send_policy_check_failed", "The central sending requirements for this message could not be fulfilled. The message has not been sent. Check the connection or contact your administrator."); } }
        internal static string SendPolicySignatureWarning { get { return Get("send_policy_signature_warning", "The central signature intended for this message could not be loaded. The message can still be sent."); } }
        internal static string SendPolicyAttachmentWarning { get { return Get("send_policy_attachment_warning", "The attachments could not be shared through NC Connector as required. They remain as normal attachments. The message can still be sent."); } }
        internal static string SendPolicyCombinedWarning { get { return Get("send_policy_combined_warning", "The central signature and required attachment sharing could not be completed. The message can still be sent; files that were not shared remain as normal attachments."); } }
        internal static string SendPolicyUnavailableBlocked { get { return Get("send_policy_unavailable_blocked", "Your organization requires enforcement of the central sending policies. The message has not been sent. Try again after the connection is restored."); } }
        internal static string EmailSignaturePolicyUnavailable { get { return Get("email_signature_policy_unavailable", "The central sending policies could not be checked. Your organization allows sending only after a successful check. Check the Nextcloud connection and availability of the NC Connector Backend. The message has not been sent and can be saved as a draft."); } }
        internal static string EmailSignatureSendReconcileFailed { get { return Get("email_signature_send_reconcile_failed", "The required central signature could not be inserted or updated correctly. The message has not been sent. Please try again. If the problem persists, contact support."); } }
        internal static string PolicyLicenseExpired { get { return Get("policy_license_expired", "Your license has expired and the grace period has ended. Pro features are no longer available. You can still use the basic features."); } }
        internal static string PolicyLicenseInactive { get { return Get("policy_license_inactive", "Your license is currently inactive. Pro features are unavailable."); } }
        internal static string PolicyLicenseInvalid { get { return Get("policy_license_invalid", "Your license is invalid. Pro features are unavailable."); } }
        internal static string PolicyLicenseActivationConflict { get { return Get("policy_license_activation_conflict", "This license is already activated for another Nextcloud installation."); } }
        internal static string PolicyLicenseActivationRequired { get { return Get("policy_license_activation_required", "License activation for this Nextcloud could not be confirmed."); } }
        internal static string PolicyLicenseOfflineExpired { get { return Get("policy_license_offline_expired", "The license could not be verified in time. Pro features are unavailable until verification succeeds."); } }
        internal static string PolicyLicenseConnectionError { get { return Get("policy_license_connection_error", "License synchronization failed. This does not mean that the license is invalid."); } }
        internal static string PolicyLicenseLastSyncFormat { get { return Get("policy_license_last_sync_format", "Last successful synchronization: {0}."); } }
        internal static string PolicyLicenseOfflineUntilFormat { get { return Get("policy_license_offline_until_format", "Offline verification deadline: {0}."); } }
        internal static string PolicyLicenseAdminHint { get { return Get("policy_license_admin_hint", "Check the license in your Nextcloud backend."); } }
        internal static string PolicyLicenseUserHint { get { return Get("policy_license_user_hint", "Please contact your Nextcloud administrator."); } }
        internal static string PolicyAdminControlledTooltip { get { return Get("policy_admin_controlled_tooltip", "Admin controlled"); } }
        internal static string TalkVersionUnknown { get { return Get("outlook_version_unknown", "unknown"); } }
        internal static string DialogOk { get { return Get("ui_button_ok", "OK"); } }
        internal static string EnterpriseRolloutSeatRequired { get { return Get("enterprise_rollout_seat_required", "This installation is centrally managed and requires an assigned, valid NC Connector Seat."); } }
        internal static string EnterpriseRolloutBackendRequired { get { return Get("enterprise_rollout_backend_required", "This installation is centrally managed. The NC Connector Backend must be installed and configured in Nextcloud before you can use NC Connector. Please contact your administrator."); } }
        internal static string EnterpriseRolloutStatusUnavailable { get { return Get("enterprise_rollout_status_unavailable", "This installation is centrally managed. Access to NC Connector could not be verified. Please check your connection and try again."); } }
        internal static string DialogCancel { get { return Get("ui_button_cancel", "Cancel"); } }

        internal static string TalkPasswordTooShort { get { return Get("talk_password_policy_error", "Password must be at least {0} characters long."); } }
        internal static string TalkDefaultTitle { get { return Get("ui_default_title", "Meeting"); } }

        internal static string TooltipAddUsers
        {
            get
            {
                return BuildTooltip(
                    Get("talk_option_add_users_title", "👤 Add users"),
                    Get("talk_option_add_users_line1", "Internal Nextcloud users are added directly to the room"),
                    Get("talk_option_add_users_line2", "The room is immediately visible in Nextcloud Talk"));
            }
        }

        internal static string TooltipAddUsersLocked
        {
            get
            {
                return BuildTooltip(
                    Get("talk_option_add_users_title", "👤 Add users"),
                    TalkSystemAddressbookRequiredMessage);
            }
        }

        internal static string TooltipAddGuests
        {
            get
            {
                return BuildTooltip(
                    Get("talk_option_add_guests_title", "🌍 Add guests"),
                    Get("talk_option_add_guests_line1", "Guests are also added directly to the room"),
                    Get("talk_option_add_guests_line2", "⚠️ They will receive a separate (additional) email with a personal access link"));
            }
        }

        internal static string TooltipAddGuestsLocked
        {
            get
            {
                return BuildTooltip(
                    Get("talk_option_add_guests_title", "🌍 Add guests"),
                    TalkSystemAddressbookRequiredMessage);
            }
        }

        internal static string TooltipModerator
        {
            get
            {
                return BuildTooltip(
                    Get("talk_option_moderator_title", "👑 Moderator delegation"),
                    Get("talk_option_moderator_line1", "The selected user is promoted after room creation."),
                    Get("talk_option_moderator_line2", "On successful delegation, the creator leaves the room."),
                    Get("talk_option_moderator_line3", "If delegation fails, room ownership remains with the creator."));
            }
        }

        internal static string TooltipModeratorLocked
        {
            get
            {
                return BuildTooltip(
                    Get("talk_option_moderator_title", "👑 Moderator delegation"),
                    TalkSystemAddressbookRequiredMessage);
            }
        }

        internal static string TooltipSearchVisible
        {
            get
            {
                return BuildTooltip(
                    Get("talk_option_listable_title", "🔍 Show in search"),
                    Get("talk_option_listable_line1", "The room can be found via Talk search"),
                    Get("talk_option_listable_line2", "⚠️ Makes it easier to find again, but is discoverable for all users."));
            }
        }

        internal static string TooltipLobby
        {
            get
            {
                return BuildTooltip(
                    Get("talk_option_lobby_title", "🚪 Lobby until start time"),
                    Get("talk_option_lobby_line1", "Participants are placed in the lobby (waiting room) before the start and cannot join the call yet"),
                    Get("talk_option_lobby_line2", "⚠️ Joining is only possible from the configured start time (or when a moderator ends the lobby)"),
                    Get("talk_option_lobby_line3", "Ideal so nobody joins the meeting/webinar too early."));
            }
        }

        internal static string TooltipRoomTypeEvent
        {
            get
            {
                return BuildTooltip(
                    Get("talk_roomtype_event_title", "📅 Event conversation"),
                    Get("talk_roomtype_event_line1", "Time-limited: for a specific appointment or occasion"),
                    Get("talk_roomtype_event_line2", "Spontaneous & lightweight: suitable for meetings, trainings or webinars"),
                    Get("talk_roomtype_event_line3", "Self-cleaning: removed automatically after some time"));
            }
        }

        internal static string TooltipRoomTypeStandard
        {
            get
            {
                return BuildTooltip(
                    Get("talk_roomtype_group_title", "🗨️ Group conversation"),
                    Get("talk_roomtype_group_line1", "Persistent: remains until it is actively deleted"),
                    Get("talk_roomtype_group_line2", "Everyday use: ideal for teams, departments, ongoing projects and recurring appointments"),
                    Get("talk_roomtype_group_line3", "With history: the entire chat can be reviewed at any time"));
            }
        }

        internal static string StatusLoginFlowStarting { get { return Get("options_loginflow_starting", "Starting login flow..."); } }
        internal static string StatusLoginFlowBrowser { get { return Get("options_loginflow_browser", "Browser opened. Please confirm the login in Nextcloud..."); } }
        internal static string StatusLoginFlowSuccess { get { return Get("options_loginflow_success", "Login successful. App password copied."); } }
        internal static string StatusLoginFlowFailure { get { return Get("outlook_loginflow_failed_with_reason", "Login failed: {0}"); } }
        internal static string StatusMissingFields { get { return Get("options_test_missing", "Please enter URL, username and app password first."); } }
        internal static string StatusServerUrlRequired { get { return Get("options_loginflow_missing", "Please enter the server URL first."); } }
        internal static string StatusInvalidServerUrl { get { return Get("outlook_status_invalid_server_url", "Please enter a valid server URL."); } }
        internal static string StatusTestRunning { get { return Get("options_test_running", "Testing connection..."); } }
        internal static string StatusTestSuccessFormat { get { return Get("outlook_test_success_format", "Connection successful{0}"); } }
        internal static string StatusTestSuccessVersionFormat { get { return Get("outlook_test_version_format", "Nextcloud {0}"); } }
        internal static string StatusTestFailureUnknown { get { return Get("outlook_test_failure_unknown", "Unknown error"); } }
        internal static string StatusTestFailure { get { return Get("outlook_test_failure_format", "Connection failed: {0}"); } }
        internal static string ConnectionDiagnosticsDialogTitle { get { return Get("outlook_connection_diagnostics_title", "Connection diagnostics"); } }
        internal static string ConnectionFailureTlsSummary { get { return Get("outlook_connection_failure_tls_summary", "TLS handshake failed."); } }
        internal static string ConnectionFailureTlsGuidance { get { return Get("outlook_connection_failure_tls_guidance", "Check the selected TLS settings in NC Connector, certificate trust, proxy/TLS inspection, and machine TLS policy."); } }
        internal static string ConnectionFailureCertificateSummary { get { return Get("outlook_connection_failure_certificate_summary", "The server certificate could not be validated."); } }
        internal static string ConnectionFailureCertificateGuidance { get { return Get("outlook_connection_failure_certificate_guidance", "Check certificate trust, hostname matching, and whether a TLS-inspecting proxy is replacing the certificate."); } }
        internal static string ConnectionFailureDnsSummary { get { return Get("outlook_connection_failure_dns_summary", "The server name could not be resolved."); } }
        internal static string ConnectionFailureDnsGuidance { get { return Get("outlook_connection_failure_dns_guidance", "Check the server URL, DNS resolution, VPN state, and whether a proxy expects a different hostname."); } }
        internal static string ConnectionFailureProxySummary { get { return Get("outlook_connection_failure_proxy_summary", "The secure connection could not be established."); } }
        internal static string ConnectionFailureProxyGuidance { get { return Get("outlook_connection_failure_proxy_guidance", "Check proxy settings, firewall rules, outbound connectivity, and whether TLS inspection is interfering with the connection."); } }
        internal static string ConnectionFailureTimeoutSummary { get { return Get("outlook_connection_failure_timeout_summary", "The connection attempt timed out."); } }
        internal static string ConnectionFailureTimeoutGuidance { get { return Get("outlook_connection_failure_timeout_guidance", "Check server reachability, proxy/firewall latency, and whether the Nextcloud server responds in time."); } }
        internal static string ConnectionFailureGenericSummary { get { return Get("outlook_connection_failure_generic_summary", "The connection to the Nextcloud server failed before any HTTP response was received."); } }
        internal static string ConnectionFailureGenericGuidance { get { return Get("outlook_connection_failure_generic_guidance", "Check server reachability, certificate trust, proxy settings, and machine TLS policy."); } }

        internal static string ErrorMissingCredentials { get { return Get("error_credentials_missing", "Please configure server URL, username, and app password in the settings first."); } }
        internal static string ConnectionSetupTitle { get { return Get("connection_setup_title", "Connect to Nextcloud"); } }
        internal static string ConnectionSetupMessage { get { return Get("connection_setup_message", "Please connect NC Connector to your Nextcloud account. Sign in through your browser or enter your username and app password."); } }
        internal static string ConnectionSignInRequired { get { return ConnectionAuthRequired; } }
        internal static string ConnectionAuthRequired { get { return Get("connection_auth_required", "The Nextcloud sign-in is no longer valid. Please sign in again."); } }
        internal static string ConnectionRateLimited { get { return Get("connection_rate_limited", "Nextcloud is currently limiting requests. Please wait and try again later."); } }
        internal static string ConnectionReauthenticate { get { return Get("connection_reauthenticate", "Sign in again"); } }
        internal static string OptionsRemoveCredentialsButton { get { return Get("options_remove_credentials_button", "Remove saved credentials"); } }
        internal static string OptionsRemoveCredentialsHint { get { return Get("options_remove_credentials_hint", "Removes the saved username and app password from this Outlook profile. Your Nextcloud URL and other settings are kept. The app password in Nextcloud is not deleted."); } }
        internal static string OptionsRemoveCredentialsConfirm { get { return Get("options_remove_credentials_confirm", "Remove saved credentials from this Outlook profile? Please finish running uploads and other NC Connector actions first."); } }
        internal static string OptionsRemoveCredentialsSuccess { get { return Get("options_remove_credentials_success", "The saved credentials have been removed. Please sign in again under General."); } }
        internal static string OptionsRemoveCredentialsFailed { get { return Get("options_remove_credentials_failed", "The saved credentials could not be removed. Please try again."); } }
        internal static string OptionsRemoveCredentialsBusy { get { return Get("options_remove_credentials_busy", "Please finish running uploads first and try again afterwards."); } }
        internal static string ErrorNoAppointment { get { return Get("outlook_error_no_appointment", "Could not determine the current appointment item."); } }
        internal static string ConfirmReplaceRoom { get { return Get("outlook_confirm_replace_room", "A Talk room already exists for this appointment. Replace it?"); } }
        internal static string ErrorAttachRoomToAppointment { get { return Get("outlook_error_attach_room_to_appointment", "The Talk room could not be added to the appointment. The previous appointment content was kept."); } }
        internal static string ErrorCreateRoom { get { return Get("ui_create_failed", "Could not create Nextcloud Talk:\n{0}\nPlease check the options."); } }
        internal static string ErrorCreateRoomUnexpected { get { return Get("outlook_error_create_room_unexpected_format", "Unexpected error while creating the Talk room: {0}"); } }
        internal static string InfoRoomCreated { get { return Get("ui_alert_room_created", "Talk room \"{0}\" has been created."); } }
        internal static string PromptOpenSettings { get { return Get("outlook_prompt_open_settings", "{0}\n\nOpen settings now?"); } }
        internal static string ErrorServerUnavailable { get { return Get("outlook_error_server_unavailable", "The Nextcloud server is currently unreachable. Please check your Internet connection."); } }
        internal static string ErrorConnectionFailed { get { return Get("outlook_error_connection_failed_format", "Connection to the Nextcloud server failed: {0}"); } }
        internal static string ErrorCredentialsNotVerified { get { return Get("outlook_error_credentials_not_verified", "Credentials could not be verified."); } }

        internal static string WarningIfbStartFailed { get { return Get("outlook_warning_ifb_start_failed_format", "IFB could not be started: {0}"); } }
        internal static string WarningRoomDeleteFailed { get { return Get("error_room_delete_failed", "Room could not be deleted: {0}"); } }
        internal static string WarningLobbyUpdateFailed { get { return Get("error_lobby_set_failed", "Lobby could not be set: {0}"); } }
        internal static string WarningDescriptionUpdateFailed { get { return Get("outlook_warning_description_update_failed_format", "Room description could not be updated: {0}"); } }
        internal static string WarningModeratorTransferFailed { get { return Get("ui_moderator_transfer_failed", "Could not transfer moderator."); } }
        internal static string WarningModeratorTransferFailedWithReasonFormat { get { return Get("ui_moderator_transfer_failed_with_reason", "Could not transfer moderator:\n{0}"); } }

        // Ribbon / Mail compose
        internal static string RibbonAppointmentGroupLabel { get { return Get("outlook_ribbon_group_label", "NC Connector"); } }
        internal static string RibbonTalkButtonLabel { get { return Get("ui_insert_button_label", "Insert Talk link"); } }
        internal static string RibbonTalkButtonScreenTip { get { return Get("outlook_ribbon_talk_screentip", "Create a Nextcloud Talk conversation"); } }
        internal static string RibbonTalkButtonSuperTip { get { return Get("outlook_ribbon_talk_supertip", "Creates a Nextcloud Talk conversation for this appointment."); } }
        internal static string RibbonExplorerTabLabel { get { return Get("outlook_ribbon_tab_label", "NC Connector"); } }
        internal static string RibbonExplorerGroupLabel { get { return Get("outlook_ribbon_config_group", "Configuration"); } }
        internal static string RibbonSettingsButtonLabel { get { return Get("outlook_ribbon_settings_label", "Settings"); } }
        internal static string RibbonSettingsScreenTip { get { return Get("outlook_ribbon_settings_screentip", "NC Connector settings"); } }
        internal static string RibbonSettingsSuperTip { get { return Get("outlook_ribbon_settings_supertip", "Manage server and credentials."); } }
        internal static string RibbonMailGroupLabel { get { return Get("outlook_ribbon_group_label", "NC Connector"); } }
        internal static string RibbonFileLinkButtonLabel { get { return Get("compose_sharing_title", "Add Nextcloud share"); } }
        internal static string RibbonFileLinkButtonScreenTip { get { return Get("outlook_ribbon_sharing_screentip", "Insert Nextcloud share link"); } }
        internal static string RibbonFileLinkButtonSuperTip { get { return Get("outlook_ribbon_sharing_supertip", "Creates a Nextcloud share link for selected files and inserts it into the message."); } }
        internal static string ErrorNoMailItem { get { return Get("outlook_error_no_mail_item", "No active mail item found."); } }
        internal static string ErrorInsertHtmlFailed { get { return Get("outlook_error_insert_html_failed_format", "Could not insert HTML into the message: {0}"); } }

        // About
        internal static string AboutVersionFormat { get { return Get("outlook_about_version_format", "Version: {0}"); } }
        internal static string AboutLicenseLabel { get { return Get("options_about_license_label", "License:"); } }
        internal static string AboutLicenseLink { get { return Get("options_about_license_value", "AGPL v3"); } }
        internal static string AboutHomepageLabel { get { return Get("options_about_homepage_label", "Homepage:"); } }
        internal static string AboutHomepageLink { get { return Get("options_about_homepage_link", "https://nc-connector.de"); } }
        internal static string AboutOverviewText
        {
            get
            {
                return Get(
                    "options_about_overview_text",
                    "More than file links\n\n"
                    + "NC Connector combines secure file sharing, Talk meetings, and attachment automation directly in Thunderbird and Outlook. "
                    + "This keeps important team workflows where they belong: in the mail and calendar client.\n\n"
                    + "What NC Connector covers\n"
                    + "- File sharing with password, expiration date, and optional separate password delivery\n"
                    + "- Create and update Talk meetings directly from calendar appointments\n"
                    + "- Attachment automation with clear rules instead of manual individual steps\n"
                    + "- Consistent sharing and invitation blocks directly in the familiar workflow\n\n"
                    + "Optional with Nextcloud backend\n"
                    + "- Central seat assignment and policy management\n"
                    + "- Custom templates and designs for shares and Talk invitations\n"
                    + "- Separate password delivery and central control for organizations\n"
                    + "- 1 seat = 1 Nextcloud user\n\n"
                    + "Without backend, the add-ins remain directly usable. With backend, central control for teams and organizations is added.");
            }
        }
        internal static string AboutMoreInfoLabel { get { return Get("options_about_more_info_label", "More information -->"); } }
        internal static string AboutMoreInfoLink { get { return Get("options_about_more_info_link", "Visit homepage"); } }
        internal static string AboutSupportNote { get { return Get("options_about_support_note", "So NC Connector for Outlook can continue to be maintained and improved for free."); } }
        internal static string AboutSupportHeading { get { return Get("options_about_support_heading", "Support"); } }
        internal static string AboutSupportLink { get { return Get("options_support_link", "PayPal: Donate"); } }
        internal static string AboutCopyright { get { return Get("outlook_about_copyright", "Copyright 2025 Bastian Kleinschmidt"); } }
        internal static string LicenseFileMissingMessage { get { return Get("outlook_license_file_missing_format", "The license file could not be found:\r\n{0}"); } }
        internal static string LicenseFileOpenErrorMessage { get { return Get("outlook_license_file_open_error_format", "The license file could not be opened: {0}"); } }

        // Sharing defaults (settings)
        internal static string FileLinkBaseLabel { get { return Get("options_sharing_base_label", "Base directory"); } }
        internal static string FileLinkBaseHint { get { return Get("options_sharing_base_hint", "Files are stored beneath this directory (e.g. \"NC Connector\")."); } }
        internal static string SharingDefaultsHeading { get { return Get("options_sharing_defaults_heading", "Default settings"); } }
        internal static string SharingDefaultShareNameLabel { get { return Get("options_sharing_default_share_name_label", "Share name"); } }
        internal static string SharingDefaultPermissionsLabel { get { return Get("options_sharing_default_permissions_label", "Default permissions"); } }
        internal static string SharingDefaultPermCreateLabel { get { return Get("options_sharing_default_perm_create", "Upload/Create"); } }
        internal static string SharingDefaultPermWriteLabel { get { return Get("options_sharing_default_perm_write", "Edit"); } }
        internal static string SharingDefaultPermDeleteLabel { get { return Get("options_sharing_default_perm_delete", "Delete"); } }
        internal static string SharingDefaultPasswordLabel { get { return Get("options_sharing_default_password_label", "Set password"); } }
        internal static string SharingDefaultPasswordSeparateLabel { get { return Get("options_sharing_default_password_separate_label", "Send password separately"); } }
        internal static string SharingPasswordDeliveryModeLabel { get { return Get("sharing_password_delivery_mode_label", "Password delivery"); } }
        internal static string SharingPasswordDeliveryPlain { get { return Get("sharing_password_delivery_plain", "Plaintext"); } }
        internal static string SharingPasswordDeliverySecrets { get { return Get("sharing_password_delivery_secrets", "Nextcloud Secret Link"); } }
        internal static string SharingPasswordDeliveryEnableSeparateTooltip { get { return Get("sharing_password_delivery_enable_separate_tooltip", "Enable separate password delivery first."); } }
        internal static string SharingPasswordDeliveryUnavailableTooltip { get { return Get("sharing_password_delivery_unavailable_tooltip", "Nextcloud Secrets is not available. Plaintext will be used."); } }
        internal static string SharingDefaultExpireDaysLabel { get { return Get("options_sharing_default_expire_days_label", "Expiration (days)"); } }
        internal static string SharingAttachmentAutomationHeading { get { return Get("options_sharing_attachments_heading", "Attachment automation"); } }
        internal static string SharingAttachmentsAlwaysConnectorLabel { get { return Get("options_sharing_attachments_always_label", "Always handle attachments via NC Connector"); } }
        internal static string SharingAttachmentsOfferAboveLabel { get { return Get("options_sharing_attachments_offer_label", "Offer upload above"); } }
        internal static string SharingAttachmentsOfferAboveUnit { get { return Get("options_sharing_attachments_offer_suffix", "MB"); } }
        internal static string SharingAttachmentLinkTargetLabel { get { return Get("options_sharing_attachment_link_target_label", "Attachment link target"); } }
        internal static string SharingAttachmentLinkTargetSharePage { get { return Get("options_sharing_attachment_link_target_share_page", "Nextcloud share page"); } }
        internal static string SharingAttachmentLinkTargetZipDownload { get { return Get("options_sharing_attachment_link_target_zip_download", "ZIP download"); } }
        internal static string SharingAttachmentLinkTargetTooltip
        {
            get
            {
                return BuildTooltip(
                    Get("options_sharing_attachment_link_target_tooltip_title", "🔗 Attachment link target"),
                    Get("options_sharing_attachment_link_target_tooltip_line1", "ZIP download downloads the shared files directly as a ZIP archive."),
                    Get("options_sharing_attachment_link_target_tooltip_line2", "The Nextcloud share page opens the share in the browser first."),
                    Get("options_sharing_attachment_link_target_tooltip_line3", "This selection applies only to attachment mode; manual shares remain unchanged."));
            }
        }
        internal static string SharingAttachmentLinkTargetInvalidUrl { get { return Get("sharing_attachment_link_target_invalid_url", "The ZIP download link could not be created from the Nextcloud share URL."); } }
        internal static string SharingAttachmentsLockText { get { return Get("options_sharing_attachments_lock_text", "Outlook's large attachment upload setting is enabled ({0} MB). This conflicts with NC Connector attachment automation. The attachment options below are locked."); } }
        internal static string SharingAttachmentsLockStep1 { get { return Get("options_sharing_attachments_lock_step1", "Open Outlook File > Options > Mail."); } }
        internal static string SharingAttachmentsLockStep2 { get { return Get("options_sharing_attachments_lock_step2", "Disable Outlook's large attachment upload option."); } }
        internal static string SharingAttachmentsLockStep3 { get { return Get("options_sharing_attachments_lock_step3", "Reopen these add-in settings."); } }
        internal static string SharingAttachmentAutomationLockedError { get { return Get("sharing_attachment_automation_locked_error", "Outlook's large attachment upload setting is enabled ({0} MB). This conflicts with NC Connector attachment automation. The attachment options below are locked."); } }

        internal static string TooltipSharingPermissions
        {
            get
            {
                return BuildTooltip(
                    Get("options_sharing_permissions_tooltip_title", "Default permissions"),
                    Get("options_sharing_permissions_tooltip_line1", "These values are used as defaults for new shares."),
                    Get("options_sharing_permissions_tooltip_line2", "They can still be adjusted in the sharing wizard."),
                    Get("options_sharing_permissions_tooltip_line3", "In attachment mode, recipient permission is always read-only."));
            }
        }

        internal static string SharingPasswordSeparateBackendRequiredTooltip
        {
            get
            {
                return Get(
                    "sharing_password_separate_backend_required_tooltip",
                    "This feature requires the Nextcloud backend.");
            }
        }

        internal static string SharingPasswordSeparateNoSeatTooltip
        {
            get
            {
                return Get(
                    "sharing_password_separate_no_seat_tooltip",
                    "Your administrator must assign an NC Connector seat to your account for this feature.");
            }
        }

        internal static string TooltipSharingAttachmentsAlways
        {
            get
            {
                return BuildTooltip(
                    Get("options_sharing_attachments_always_tooltip_title", "Always via NC Connector"),
                    Get("options_sharing_attachments_always_tooltip_line1", "New attachments are removed from the compose mail and processed via NC Connector."),
                    Get("options_sharing_attachments_always_tooltip_line2", "The sharing wizard opens directly in the file step."),
                    Get("options_sharing_attachments_always_tooltip_line3", "The final mail contains share links instead of physical attachments."));
            }
        }

        internal static string TooltipSharingAttachmentsOffer
        {
            get
            {
                return BuildTooltip(
                    Get("options_sharing_attachments_offer_tooltip_title", "Attachment threshold"),
                    Get("options_sharing_attachments_offer_tooltip_line1", "The total size of all attachments is evaluated."),
                    Get("options_sharing_attachments_offer_tooltip_line2", "If exceeded, you can share via NC Connector or remove the last selected attachment batch."),
                    Get("options_sharing_attachments_offer_tooltip_line3", "The remove action returns the mail to a below-threshold state."));
            }
        }

        // Sharing wizard
        internal static string SharingAlreadyInserted { get { return Get("sharing_already_inserted", "This message already contains a Nextcloud share. Additional files remain regular attachments."); } }
        internal static string SharingFinishBeforeSend { get { return Get("sharing_finish_before_send", "Finish or cancel the open Nextcloud sharing wizard before sending this message."); } }
        internal static string FileLinkNoFilesConfirm { get { return Get("sharing_confirm_no_files_message", "No files or folders were added to this share. Recipients can only upload their own files. Do you want to continue?"); } }
        internal static string FileLinkPermissionRead { get { return Get("sharing_permission_read", "Read"); } }
        internal static string FileLinkPermissionCreate { get { return Get("sharing_permission_create", "Upload"); } }
        internal static string FileLinkPermissionWrite { get { return Get("sharing_permission_write", "Modify"); } }
        internal static string FileLinkPermissionDelete { get { return Get("sharing_permission_delete", "Delete"); } }
        internal static string FileLinkWizardTitle { get { return Get("sharing_wizard_title", "Nextcloud Share"); } }
        internal static string FileLinkWizardStepShare { get { return Get("sharing_heading_permissions", "Share settings"); } }
        internal static string FileLinkWizardStepExpire { get { return Get("sharing_step_expire", "Expiration date"); } }
        internal static string FileLinkWizardStepFiles { get { return Get("sharing_step_files_title", "Build share"); } }
        internal static string FileLinkWizardStepNote { get { return Get("sharing_step_note", "Note & finish"); } }
        internal static string FileLinkWizardShareNameLabel { get { return Get("sharing_share_name_label", "Share name"); } }
        internal static string FileLinkWizardPermissionsLabel { get { return Get("sharing_step_security", "Permissions"); } }
        internal static string FileLinkWizardFallbackShareName { get { return Get("outlook_sharing_fallback_share_name", "Share"); } }
        internal static string FileLinkWizardPasswordToggle { get { return Get("sharing_password_toggle", "Set password"); } }
        internal static string FileLinkWizardPasswordSeparateToggle { get { return Get("sharing_password_separate_toggle", "Send password in separate email"); } }
        internal static string FileLinkWizardExpireToggle { get { return Get("sharing_expire_toggle", "Set expiration date"); } }
        internal static string FileLinkWizardExpireHint { get { return Get("sharing_expire_hint", "After this date the link is no longer available."); } }
        internal static string FileLinkQueueTargetFolder { get { return Get("sharing_base_path_info", "Target folder:"); } }
        internal static string FileLinkQueueAddLocal { get { return Get("sharing_button_add_local", "+ Local"); } }
        internal static string FileLinkQueueAddNextcloud { get { return Get("sharing_button_add_nextcloud", "+ My Nextcloud"); } }
        internal static string FileLinkQueueSelectFiles { get { return Get("sharing_button_add_nextcloud_files", "Select files"); } }
        internal static string FileLinkQueueSelectFolder { get { return Get("sharing_button_add_nextcloud_folder", "Select folder"); } }
        internal static string FileLinkQueueSourceLocal { get { return Get("sharing_source_local", "Local"); } }
        internal static string FileLinkQueueSourceNextcloud { get { return Get("sharing_source_nextcloud", "My Nextcloud"); } }
        internal static string FileLinkQueueEntriesSummary { get { return Get("sharing_queue_entries_summary", "Entries: {0}"); } }
        internal static string FileLinkQueueSourcesSummary { get { return Get("sharing_queue_sources_summary", "Sources: {0}"); } }
        internal static string FileLinkQueueTotalSummary { get { return Get("sharing_queue_total_summary", "Total: {0}"); } }
        internal static string FileLinkQueueStorageLoading { get { return Get("sharing_queue_storage_loading", "Loading storage information..."); } }
        internal static string FileLinkQueueStorageAvailable { get { return Get("sharing_queue_storage_available", "Free space: {0} of {1}"); } }
        internal static string FileLinkQueueStorageUnlimited { get { return Get("sharing_queue_storage_unlimited", "No storage limit · {0} used"); } }
        internal static string FileLinkQueueStorageUnknown { get { return Get("sharing_queue_storage_unknown", "Storage information unavailable"); } }
        internal static string FileLinkQueueStorageInsufficient { get { return Get("sharing_queue_storage_insufficient", "Required: {0} · Available: {1}"); } }
        internal static string FileLinkQueueExpandFolder { get { return Get("sharing_queue_expand_folder", "Expand folder {0}"); } }
        internal static string FileLinkQueueCollapseFolder { get { return Get("sharing_queue_collapse_folder", "Collapse folder {0}"); } }
        internal static string FileLinkQueueRemoveItem { get { return Get("sharing_queue_remove_item", "Remove {0}"); } }
        internal static string FileLinkQueueWaiting { get { return Get("sharing_status_waiting", "Waiting"); } }
        internal static string FileLinkQueueEmpty { get { return Get("sharing_files_empty", "No files selected."); } }
        internal static string FileLinkQueueReadFailedFormat { get { return Get("outlook_sharing_queue_read_failed", "The selected item could not be read: {0}"); } }
        internal static string FileLinkWizardNoteToggle { get { return Get("sharing_note_toggle", "Add note for recipients"); } }
        internal static string FileLinkWizardUploadButton { get { return Get("sharing_button_upload", "Upload"); } }
        internal static string FileLinkWizardFinishButton { get { return Get("sharing_button_finish", "Create share"); } }
        internal static string FileLinkWizardShareNameRequired { get { return Get("sharing_error_share_name", "Please enter a share name."); } }
        internal static string FileLinkWizardExpireMustBeFuture { get { return Get("outlook_sharing_expire_must_be_future", "The expiration date must be in the future."); } }
        internal static string FileLinkWizardSelectFileOrFolder { get { return Get("outlook_sharing_select_file_or_folder", "Please select at least one file or folder."); } }
        internal static string FileLinkWizardUploadFirst { get { return Get("outlook_sharing_upload_first", "Please upload the selected files first."); } }
        internal static string FileLinkWizardCreatingShare { get { return Get("sharing_progress_label", "Creating share..."); } }
        internal static string FileLinkWizardCreateFailedFormat { get { return Get("outlook_sharing_create_failed_format", "Could not create share: {0}"); } }
        internal static string FileLinkWizardStatusCheckingFolder { get { return Get("sharing_status_checking_folder", "Checking folder availability..."); } }
        internal static string FileLinkWizardFolderExistsFormat { get { return Get("sharing_error_folder_exists", "A share folder with this name already exists. Please choose a different name."); } }
        internal static string FileLinkWizardFolderCheckFailedFormat { get { return Get("outlook_sharing_folder_check_failed_format", "Could not check share folder: {0}"); } }
        internal static string FileLinkWizardStatusSuccess { get { return Get("sharing_status_done_row", "Done"); } }
        internal static string FileLinkWizardStatusError { get { return Get("sharing_status_error_row", "Error"); } }
        internal static string FileLinkWizardStatusCancelled { get { return Get("outlook_sharing_status_cancelled", "Cancelled"); } }
        internal static string FileLinkWizardStatusScanning { get { return Get("sharing_status_scanning", "Scanning files and folders..."); } }
        internal static string FileLinkWizardStatusCalculatingChecksumsFormat { get { return Get("sharing_status_calculating_checksums", "Calculating checksums ({0} / {1})..."); } }
        internal static string FileLinkWizardStatusPreparingFoldersFormat { get { return Get("sharing_status_preparing_folders", "Preparing folders ({0} / {1})..."); } }
        internal static string FileLinkWizardStatusUploadingSummaryFormat { get { return Get("sharing_status_uploading_summary", "Uploading files ({0} / {1}) — {2} / {3} — {4}"); } }
        internal static string FileLinkWizardStatusSpeedKbpsFormat { get { return Get("sharing_status_speed_kbps", "$1 KB/s"); } }
        internal static string FileLinkWizardUploadCancelledMessage { get { return Get("outlook_sharing_upload_cancelled", "Upload was cancelled."); } }
        internal static string FileLinkWizardUploadFailed { get { return Get("outlook_sharing_upload_failed", "Upload failed."); } }
        internal static string FileLinkWizardUploadFailedFormat { get { return Get("outlook_sharing_upload_failed_format", "Upload failed: {0}"); } }
        internal static string NextcloudPickerLoadFailed { get { return Get("outlook_nextcloud_picker_load_failed", "The Nextcloud folder could not be loaded."); } }
        internal static string FileLinkSourceMyNextcloud { get { return Get("outlook_sharing_source_my_nextcloud", "My Nextcloud"); } }
        internal static string NextcloudPickerFilesTitle { get { return Get("outlook_nextcloud_picker_files_title", "Select files"); } }
        internal static string NextcloudPickerFolderTitle { get { return Get("outlook_nextcloud_picker_folder_title", "Select folder"); } }
        internal static string NextcloudPickerFilterPlaceholder { get { return Get("outlook_nextcloud_picker_filter_placeholder", "Filter by name..."); } }
        internal static string NextcloudPickerNavigateBack { get { return Get("outlook_nextcloud_picker_navigate_back", "Back"); } }
        internal static string NextcloudPickerNavigateForward { get { return Get("outlook_nextcloud_picker_navigate_forward", "Forward"); } }
        internal static string NextcloudPickerNavigateUp { get { return Get("outlook_nextcloud_picker_navigate_up", "Up one level"); } }
        internal static string NextcloudPickerRefresh { get { return Get("outlook_nextcloud_picker_refresh", "Refresh"); } }
        internal static string NextcloudPickerColumnName { get { return Get("outlook_nextcloud_picker_column_name", "Name"); } }
        internal static string NextcloudPickerColumnSize { get { return Get("outlook_nextcloud_picker_column_size", "Size"); } }
        internal static string NextcloudPickerColumnModified { get { return Get("outlook_nextcloud_picker_column_modified", "Modified"); } }
        internal static string NextcloudPickerNoSelection { get { return Get("outlook_nextcloud_picker_no_selection", "No file selected"); } }
        internal static string NextcloudPickerNoPreview { get { return Get("outlook_nextcloud_picker_no_preview", "No preview available"); } }
        internal static string NextcloudPickerMultipleSelectionFormat { get { return Get("outlook_nextcloud_picker_multiple_selection", "Selected items: {0}"); } }
        internal static string NextcloudPickerPreviewLoading { get { return Get("outlook_nextcloud_picker_preview_loading", "Loading preview..."); } }
        internal static string NextcloudPickerPreviewLoadFailed { get { return Get("outlook_nextcloud_picker_preview_load_failed", "Could not load preview"); } }
        internal static string NextcloudPickerPreviewSkipped { get { return Get("outlook_nextcloud_picker_preview_skipped", "Preview skipped for large files"); } }
        internal static string NextcloudPickerCloseButton { get { return Get("outlook_nextcloud_picker_close_button", "Close"); } }
        internal static string NextcloudPickerSelectFilesButton { get { return Get("outlook_nextcloud_picker_select_files_button", "Select files"); } }
        internal static string NextcloudPickerSelectFolderButton { get { return Get("outlook_nextcloud_picker_select_folder_button", "Select Current Folder"); } }
        internal static string NextcloudPickerLoading { get { return Get("outlook_nextcloud_picker_loading", "Loading folder..."); } }
        internal static string NextcloudPickerReadingFolder { get { return Get("outlook_nextcloud_picker_reading_folder", "Reading folder contents..."); } }
        internal static string NextcloudPickerStorageUsedFormat { get { return Get("outlook_nextcloud_picker_storage_used", "Storage: {0} used"); } }
        internal static string NextcloudPickerStorageOfFormat { get { return Get("outlook_nextcloud_picker_storage_of", "Storage: {0} of {1} used"); } }
        internal static string FileLinkUploadSourceChanged { get { return Get("outlook_sharing_source_changed", "A selected file changed after scanning. Start the upload again."); } }
        internal static string FileLinkUploadLinkedItemUnsupported { get { return Get("outlook_sharing_linked_item_unsupported", "The selection contains a symbolic link or junction. Remove the linked item and start the upload again."); } }
        internal static string FileLinkUploadInsufficientStorage { get { return Get("outlook_sharing_insufficient_storage", "Nextcloud does not have enough free storage for this upload."); } }
        internal static string NextcloudMinimumVersionRequiredFormat { get { return Get("outlook_nextcloud_minimum_version_required", "NC Connector requires Nextcloud 32 or newer. Detected version: {0}"); } }
        internal static string FileLinkWizardRenameFolderTitle { get { return Get("outlook_sharing_rename_folder_title", "Rename folder"); } }
        internal static string FileLinkWizardRenameFileTitle { get { return Get("outlook_sharing_rename_file_title", "Rename file"); } }
        internal static string FileLinkWizardRenameFolderPrompt { get { return Get("outlook_sharing_rename_folder_prompt", "Please enter a new folder name:"); } }
        internal static string FileLinkWizardRenameDuplicatePrompt { get { return Get("sharing_prompt_rename_duplicate", "The file \"$1\" already exists in the queue. Please enter a new name."); } }
        internal static string FileLinkWizardAttachmentModeReasonThreshold { get { return Get("sharing_attachment_mode_reason_threshold", "Attachment threshold exceeded: {0} > {1}. Last added: \"{2}\" ({3}). These attachments will be shared with NC Connector."); } }
        internal static string FileLinkWizardAttachmentModeReasonAlways { get { return Get("sharing_attachment_mode_reason_always", "Attachment mode is active. Selected attachments will be shared with NC Connector."); } }
        internal static string AttachmentPolicyPending { get { return Get("outlook_attachment_policy_pending", "Attachment rules are being updated. Please try sending again in a moment."); } }
        internal static string AttachmentRoutingRequired { get { return Get("outlook_attachment_routing_required", "The attachments for this message must be shared through NC Connector. Share the files or remove the affected attachments. The message has not been sent."); } }

        internal static string AttachmentPromptTitle { get { return Get("sharing_attachment_prompt_title", "Attachment limit exceeded"); } }
        internal static string AttachmentPromptReason { get { return Get("sharing_attachment_prompt_reason", "The total attachment size is {0} and exceeds the configured limit of {1}. Last added: \"{2}\" ({3})."); } }
        internal static string AttachmentPromptShare { get { return Get("sharing_attachment_prompt_share", "Share with NC Connector"); } }
        internal static string AttachmentPromptRemoveLast { get { return Get("sharing_attachment_prompt_remove_last", "Remove last selected attachments"); } }
        internal static string AttachmentPromptLastUnknown { get { return Get("sharing_attachment_prompt_last_unknown", "Unknown attachment"); } }

        internal static string SharingPasswordMailSubject { get { return Get("sharing_password_mail_subject", "Password for shared link"); } }
        internal static string SharingPasswordMailSubjectWithLabel { get { return Get("sharing_password_mail_subject_with_label", "Password for shared link: {0}"); } }
        internal static string SharingPasswordMailNotificationTitle { get { return Get("sharing_password_mail_notify_title", "NC Connector"); } }
        internal static string SharingPasswordMailNotificationSuccess { get { return Get("sharing_password_mail_notify_success", "Password email sent to {0} recipient(s)."); } }
        internal static string SharingPasswordSecretsFallbackWarning { get { return Get("sharing_password_secrets_fallback_warning", "Nextcloud Secrets is not available. The password will instead be provided in a separate plain-text email."); } }

        internal static string ResourceRibbonLabel { get { return Get("outlook_resource_ribbon_label", "Add Nextcloud resource"); } }
        internal static string ResourceRibbonTooltip { get { return Get("outlook_resource_ribbon_tooltip", "Select a Nextcloud room and resources for this appointment."); } }
        internal static string ResourceDialogTitle { get { return Get("outlook_resource_dialog_title", "Nextcloud rooms and resources"); } }
        internal static string ResourceSearchLabel { get { return Get("outlook_resource_search_label", "Search"); } }
        internal static string ResourceGroupByLabel { get { return Get("outlook_resource_group_by_label", "Group by"); } }
        internal static string ResourceGroupingNone { get { return Get("outlook_resource_grouping_none", "None"); } }
        internal static string ResourceFilterAny { get { return Get("outlook_resource_filter_any", "Any"); } }
        internal static string ResourceMinimumCapacity { get { return Get("outlook_resource_minimum_capacity", "Minimum capacity"); } }
        internal static string ResourceExpandAll { get { return Get("outlook_resource_expand_all", "Expand all"); } }
        internal static string ResourceCollapseAll { get { return Get("outlook_resource_collapse_all", "Collapse all"); } }
        internal static string ResourceExpandGroup { get { return Get("outlook_resource_expand_group", "Expand group"); } }
        internal static string ResourceCollapseGroup { get { return Get("outlook_resource_collapse_group", "Collapse group"); } }
        internal static string ResourceFeaturesFilter { get { return Get("outlook_resource_features_filter", "Features (all required)"); } }
        internal static string ResourceFeaturesSelected { get { return Get("outlook_resource_features_selected", "{0} selected"); } }
        internal static string ResourceClearFilters { get { return Get("outlook_resource_clear_filters", "Reset filters"); } }
        internal static string ResourceWithoutInformation { get { return Get("outlook_resource_without_information", "Not specified"); } }
        internal static string ResourceOnlyAvailable { get { return Get("outlook_resource_only_available", "Only available"); } }
        internal static string ResourceAvailabilityLabel { get { return Get("outlook_resource_availability_label", "Availability"); } }
        internal static string ResourceAvailable { get { return Get("outlook_resource_available", "Available"); } }
        internal static string ResourceBusy { get { return Get("outlook_resource_busy", "Busy"); } }
        internal static string ResourceUnknown { get { return Get("outlook_resource_unknown", "Unknown"); } }
        internal static string ResourceChecking { get { return Get("outlook_resource_checking", "Checking…"); } }
        internal static string ResourceShowAvailability { get { return Get("outlook_resource_show_availability", "Show availability"); } }
        internal static string ResourceAppointmentIntervalLabel { get { return Get("outlook_resource_appointment_interval_label", "Appointment"); } }
        internal static string ResourceAvailabilityTitle { get { return Get("outlook_resource_availability_title", "Resource availability"); } }
        internal static string ResourceDateLabel { get { return Get("outlook_resource_date_label", "Date"); } }
        internal static string ResourcePreviousDay { get { return Get("outlook_resource_previous_day", "Previous day"); } }
        internal static string ResourceNextDay { get { return Get("outlook_resource_next_day", "Next day"); } }
        internal static string ResourceTimeZoneLabel { get { return Get("outlook_resource_time_zone_label", "Time zone"); } }
        internal static string ResourceToday { get { return Get("outlook_resource_today", "Today"); } }
        internal static string ResourceAvailabilityFailed { get { return Get("outlook_resource_availability_failed", "Availability could not be retrieved."); } }
        internal static string ResourceGroupingSaveFailed { get { return Get("outlook_resource_grouping_save_failed", "The grouping preference could not be saved."); } }
        internal static string ResourceCloseButton { get { return Get("outlook_resource_close_button", "Close"); } }
        internal static string ResourceAppointmentChanged { get { return Get("outlook_resource_appointment_changed", "The appointment time has changed. Open the resource picker again to check availability."); } }
        internal static string ResourceRoomsLabel { get { return Get("outlook_resource_rooms_label", "Rooms"); } }
        internal static string ResourceResourcesLabel { get { return Get("outlook_resource_resources_label", "Resources"); } }
        internal static string ResourceNameLabel { get { return Get("outlook_resource_name_label", "Name"); } }
        internal static string ResourceKindLabel { get { return Get("outlook_resource_kind_label", "Type"); } }
        internal static string ResourceCalendarAddressLabel { get { return Get("outlook_resource_calendar_address_label", "Calendar address"); } }
        internal static string ResourceRoomTypeLabel { get { return Get("outlook_resource_room_type_label", "Room type"); } }
        internal static string ResourceTypeLabel { get { return Get("outlook_resource_type_label", "Resource type"); } }
        internal static string ResourceCapacityLabel { get { return Get("outlook_resource_capacity_label", "Seats"); } }
        internal static string ResourceBuildingLabel { get { return Get("outlook_resource_building_label", "Building"); } }
        internal static string ResourceAddressLabel { get { return Get("outlook_resource_address_label", "Address"); } }
        internal static string ResourceFloorLabel { get { return Get("outlook_resource_floor_label", "Floor"); } }
        internal static string ResourceRoomNumberLabel { get { return Get("outlook_resource_room_number_label", "Room number"); } }
        internal static string ResourceFeaturesLabel { get { return Get("outlook_resource_features_label", "Equipment"); } }
        internal static string ResourceRoomKind { get { return Get("outlook_resource_room_kind", "Room"); } }
        internal static string ResourceOtherKind { get { return Get("outlook_resource_other_kind", "Resource"); } }
        internal static string ResourceNotProvided { get { return Get("outlook_resource_not_provided", "Not provided"); } }
        internal static string ResourceSelectionHint { get { return Get("outlook_resource_selection_hint", "Select at most one room and any number of resources."); } }
        internal static string ResourceIfbDisabledHint { get { return Get("outlook_resource_ifb_disabled_hint", "Internet Free/Busy is disabled. Enable it in Settings to see availability in the Scheduling Assistant."); } }
        internal static string ResourceNoResults { get { return Get("outlook_resource_no_results", "No matching rooms or resources."); } }
        internal static string ResourceApplyButton { get { return Get("outlook_resource_apply_button", "Apply"); } }
        internal static string ResourceLoadFailed { get { return Get("outlook_resource_load_failed", "The Nextcloud rooms and resources could not be loaded. Please check the connection and try again."); } }
        internal static string ResourceApplyFailed { get { return Get("outlook_resource_apply_failed", "The selection could not be applied completely. Check the appointment's resources and location before saving."); } }
        internal static string ResourceEditableAppointmentRequired { get { return Get("outlook_resource_editable_appointment_required", "Open an editable appointment that you organize to add Nextcloud resources."); } }
        internal static string ResourceBookingHint { get { return Get("outlook_resource_booking_hint", "Booking requires CalDAV Synchronizer configured for this Nextcloud calendar. NC Connector adds the selection to the appointment but does not make a booking."); } }

        // Generic dialog title
        internal static string DialogTitle { get { return Get("extName", "NC Connector for Outlook"); } }
    }
}
