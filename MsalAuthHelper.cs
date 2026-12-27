// Copyright © 2016-2027  ASM-SW
//asm-sw@outlook.com  https://github.com/asm-sw

using Microsoft.Identity.Client;
using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Runtime.Versioning;
using System.Security.Cryptography;
using System.Threading;
using System.Threading.Tasks;

namespace EmailWithAttachedFile
{
    /// <summary>
    /// Acquires OAuth 2.0 access tokens for SMTP AUTH via MSAL public client flow
    /// with a DPAPI-encrypted local token cache.
    /// </summary>
    [SupportedOSPlatform("windows")]
    internal static class MsalAuthHelper
    {
        private static readonly Lock CacheLock = new();
        private static readonly string CacheFilePath = Path.Combine(
            Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
            "EmailWithAttachedFile",
            "msal_cache.dat");

        /// <summary>
        /// Acquires an SMTP OAuth 2.0 access token silently from cache, falling back
        /// to interactive system-browser authentication when user interaction is required.
        /// </summary>
        public static async Task<string> GetSmtpAccessTokenAsync(
            ConfigurationEmailWAF config,
            CancellationToken cancellationToken = default)
        {
            ArgumentNullException.ThrowIfNull(config);

            IPublicClientApplication app = PublicClientApplicationBuilder
                .Create(config.ClientId)
                .WithAuthority(AzureCloudInstance.AzurePublic, config.TenantId)
                .WithRedirectUri("http://localhost")
                .Build();

            ConfigureTokenCache(app.UserTokenCache);

            IEnumerable<IAccount> accounts = await app.GetAccountsAsync().ConfigureAwait(false);
            IAccount cachedAccount = accounts.FirstOrDefault(account =>
                string.Equals(account.Username, config.FromEmail, StringComparison.OrdinalIgnoreCase))
                ?? accounts.FirstOrDefault();

            AuthenticationResult result;
            try
            {
                result = await app
                    .AcquireTokenSilent(config.SmtpScopes, cachedAccount)
                    .ExecuteAsync(cancellationToken)
                    .ConfigureAwait(false);
            }
            catch (MsalUiRequiredException)
            {
                result = await app
                    .AcquireTokenInteractive(config.SmtpScopes)
                    .WithLoginHint(config.FromEmail)
                    .WithUseEmbeddedWebView(false)
                    .ExecuteAsync(cancellationToken)
                    .ConfigureAwait(false);
            }

            return result.AccessToken;
        }

        private static void ConfigureTokenCache(ITokenCache tokenCache)
        {
            tokenCache.SetBeforeAccess(args =>
            {
                lock (CacheLock)
                {
                    if (!File.Exists(CacheFilePath))
                        return;

                    byte[] encryptedBytes = File.ReadAllBytes(CacheFilePath);
                    byte[] plainBytes = ProtectedData.Unprotect(encryptedBytes, null, DataProtectionScope.CurrentUser);
                    args.TokenCache.DeserializeMsalV3(plainBytes);
                }
            });

            tokenCache.SetAfterAccess(args =>
            {
                if (!args.HasStateChanged)
                    return;

                lock (CacheLock)
                {
                    string directory = Path.GetDirectoryName(CacheFilePath);
                    if (!string.IsNullOrEmpty(directory) && !Directory.Exists(directory))
                        Directory.CreateDirectory(directory);

                    byte[] plainBytes = args.TokenCache.SerializeMsalV3();
                    byte[] encryptedBytes = ProtectedData.Protect(plainBytes, null, DataProtectionScope.CurrentUser);
                    File.WriteAllBytes(CacheFilePath, encryptedBytes);
                }
            });
        }
    }
}
