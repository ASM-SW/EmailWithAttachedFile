// Copyright © 2016-2027  ASM-SW
//asm-sw@outlook.com  https://github.com/asm-sw

using MailKit;
using MailKit.Net.Smtp;
using MailKit.Security;
using MimeKit;
using System;
using System.Globalization;
using System.IO;
using System.Runtime.Versioning;
using System.Text;
using System.Threading;
using System.Threading.Tasks;

namespace EmailWithAttachedFile
{
    /// <summary>
    /// This class sends email with an attached file.  The email is based on a text template file.  The attached file can be any file type.
    /// The token:  "<NAME>" in the template file is replaced with a string passed into the sender.
    /// </summary>
    [SupportedOSPlatform("windows")]
    sealed class EmailSender : IDisposable
    {
        private static readonly TimeSpan MinSendInterval = TimeSpan.FromMilliseconds(2150);
        private static readonly TimeSpan RetryDelay = TimeSpan.FromSeconds(6);
        private const string NameToken = "<NAME>";
        private const string ProtocolLogFileName = "EmailWithAttachedFileSmtp.log";
        private const long MaxProtocolLogBytes = 1024 * 1024;

        private ConfigurationEmailWAF m_config;
        private bool m_init;
        private string m_emailTemplate = string.Empty;
        private FilteredSmtpProtocolLogger m_logger;
        private SmtpClient m_client;
        private DateTime m_lastSentUtc = DateTime.MinValue;
        private bool m_disposed;

        public EmailSender()
        {
            RotateProtocolLogIfNeeded();
        }

        /// <summary>
        /// Checks to see if the template file exists and reads it.
        /// Checks that the token is in the template file, and displays a warning if it is missing.
        /// </summary>
        /// <param name="config"></param>
        /// <param name="errMsg"></param>
        /// <returns></returns>
        public bool Init(ref ConfigurationEmailWAF config, out StringBuilder errMsg)
        {
            errMsg = new StringBuilder();
            m_config = config;
            m_init = true;

            if (!File.Exists(m_config.TemplateFileName))
            {
                errMsg.AppendFormat(CultureInfo.CurrentCulture, "ERROR: Template file does not exist: {0}\n", m_config.TemplateFileName);
                m_init = false;
            }

            try
            {
                using StreamReader streamReader = new(m_config.TemplateFileName);
                m_emailTemplate = streamReader.ReadToEnd();
            }
            catch (Exception ex)
            {
                errMsg.AppendFormat(CultureInfo.CurrentCulture, "ERROR: {0}\n", ex.Message);
                m_init = false;
                return m_init;
            }

            if (m_emailTemplate.IndexOf(NameToken, StringComparison.OrdinalIgnoreCase) < 0)
                errMsg.AppendLine("WARNING:  template file does not contain the token \"<NAME>\"");

            return m_init;
        }

        /// <summary>
        /// Sends an email
        /// </summary>
        /// <param name="name">This is used to replace the name token in the template file </param>
        /// <param name="email">email address list to send the email to.  Separate emails with a semicolon</param>
        /// <param name="fileName">filename to attach to the file</param>
        /// <param name="errMsg">If the method returns false, contains an error message</param>
        /// <returns>true if no errors occurred</returns>
        public bool SendMail(string name, string email, string fileName, out string errMsg)
        {
            return SendMail(name, email, fileName, out errMsg, CancellationToken.None);
        }

        /// <summary>
        /// Sends an email with cancellation support during pacing, retry waits, and SMTP I/O.
        /// </summary>
        public bool SendMail(string name, string email, string fileName, out string errMsg, CancellationToken cancellationToken)
        {
            errMsg = string.Empty;
            if (!m_init)
            {
                errMsg = "ERROR:  Email Sender has not been initialized";
                return false;
            }

            string body = m_emailTemplate.Replace(NameToken, name);
            try
            {
                BodyBuilder builder = new() { TextBody = body };
                builder.Attachments.Add(fileName, cancellationToken);

                using MimeMessage mail = new();
                mail.From.Add(MailboxAddress.Parse(m_config.FromEmail));

                string[] emailList = email.Split(';');
                foreach (string emailItem in emailList)
                {
                    string item = emailItem.Trim();
                    if (!string.IsNullOrWhiteSpace(item))
                        mail.To.Add(MailboxAddress.Parse(item));
                }

                mail.Subject = m_config.MailSubject;
                mail.Body = builder.ToMessageBody();

                SendMessageWithRetryAsync(mail, cancellationToken).GetAwaiter().GetResult();
            }
            catch (OperationCanceledException)
            {
                errMsg = $"Cancelled sending mail to: {name}, {email}";
                return false;
            }
            catch (Exception ex)
            {
                errMsg = $"ERROR sending mail to: {name}, {email}\n\t{ex.Message}";
                return false;
            }

            return true;
        }

        /// <summary>
        /// Disconnects and disposes the active SMTP connection, if any.
        /// </summary>
        public void Disconnect()
        {
            if (m_client is not null)
            {
                try
                {
                    if (m_client.IsConnected)
                        m_client.Disconnect(true);
                }
                catch (Exception)
                {
                    // Best-effort disconnect during cleanup.
                }
                finally
                {
                    m_client.Dispose();
                    m_client = null;
                }
            }

            m_logger?.Dispose();
            m_logger = null;
        }

        public void Dispose()
        {
            if (m_disposed)
                return;

            Disconnect();
            m_disposed = true;
        }

        private async Task SendMessageWithRetryAsync(MimeMessage mail, CancellationToken cancellationToken)
        {
            await EnsureConnectedAsync(cancellationToken).ConfigureAwait(false);
            await EnforceRateLimitAsync(cancellationToken).ConfigureAwait(false);

            try
            {
                await m_client.SendAsync(mail, cancellationToken).ConfigureAwait(false);
                m_lastSentUtc = DateTime.UtcNow;
            }
            catch (SmtpCommandException ex) when ((int)ex.StatusCode is >= 400 and < 500)
            {
                await Task.Delay(RetryDelay, cancellationToken).ConfigureAwait(false);
                await EnsureConnectedAsync(cancellationToken).ConfigureAwait(false);
                await m_client.SendAsync(mail, cancellationToken).ConfigureAwait(false);
                m_lastSentUtc = DateTime.UtcNow;
            }
        }

        private async Task EnsureConnectedAsync(CancellationToken cancellationToken)
        {
            if (m_client is not null && m_client.IsConnected && m_client.IsAuthenticated)
                return;

            Disconnect();

            string logPath = GetProtocolLogPath();
            string logDir = Path.GetDirectoryName(logPath);
            if (!string.IsNullOrEmpty(logDir) && !Directory.Exists(logDir))
                Directory.CreateDirectory(logDir);

            ProtocolLogger innerLogger = new(logPath)
            {
                RedactSecrets = true
            };
            m_logger = new FilteredSmtpProtocolLogger(innerLogger);
            m_client = new SmtpClient(m_logger)
            {
                Timeout = 10000
            };

            string accessToken = await MsalAuthHelper
                .GetSmtpAccessTokenAsync(m_config, cancellationToken)
                .ConfigureAwait(false);

            await m_client
                .ConnectAsync(m_config.SmtpServer, m_config.SmtpPort, SecureSocketOptions.StartTls, cancellationToken)
                .ConfigureAwait(false);

            SaslMechanismOAuth2 oauth2 = new(m_config.FromEmail, accessToken);
            await m_client
                .AuthenticateAsync(oauth2, cancellationToken)
                .ConfigureAwait(false);
        }

        public static string GetProtocolLogPath()
        {
            return Path.Combine(Path.GetTempPath(), ProtocolLogFileName);
        }

        private static void RotateProtocolLogIfNeeded()
        {
            string logPath = GetProtocolLogPath();
            if (!File.Exists(logPath))
                return;

            FileInfo logInfo = new(logPath);
            if (logInfo.Length <= MaxProtocolLogBytes)
                return;

            string backupPath = Path.ChangeExtension(logPath, ".bak");
            if (File.Exists(backupPath))
                File.Delete(backupPath);

            File.Move(logPath, backupPath);
        }

        private async Task EnforceRateLimitAsync(CancellationToken cancellationToken)
        {
            if (m_lastSentUtc == DateTime.MinValue)
                return;

            TimeSpan elapsed = DateTime.UtcNow - m_lastSentUtc;
            if (elapsed < MinSendInterval)
            {
                TimeSpan remaining = MinSendInterval - elapsed;
                await Task.Delay(remaining, cancellationToken).ConfigureAwait(false);
            }
        }

        /// <summary>
        /// Wraps <see cref="ProtocolLogger"/> to omit SMTP DATA payloads (message bodies and attachments)
        /// while preserving all SMTP handshake, command, and server response lines.
        /// </summary>
        private sealed class FilteredSmtpProtocolLogger(ProtocolLogger inner) : IProtocolLogger
        {
            private static readonly byte[] OmittedNotice = Encoding.ASCII.GetBytes("<message body and attachments omitted>\r\n");
            private static readonly byte[] DataTerminatorNotice = Encoding.ASCII.GetBytes(".\r\n");
            private static readonly byte[] DataEndSequence = "\r\n.\r\n"u8.ToArray();

            private readonly ProtocolLogger m_inner = inner;
            private readonly byte[] m_tail = new byte[5];
            private int m_tailLength;
            private bool m_inData;
            private bool m_loggedOmittedNotice;

            public IAuthenticationSecretDetector AuthenticationSecretDetector
            {
                get => m_inner.AuthenticationSecretDetector;
                set => m_inner.AuthenticationSecretDetector = value;
            }

            public void LogConnect(Uri uri) => m_inner.LogConnect(uri);

            public void LogClient(byte[] buffer, int offset, int count)
            {
                if (!m_inData)
                {
                    m_inner.LogClient(buffer, offset, count);
                    return;
                }

                if (!m_loggedOmittedNotice)
                {
                    m_inner.LogClient(OmittedNotice, 0, OmittedNotice.Length);
                    m_loggedOmittedNotice = true;
                }

                if (ContainsDataEnd(buffer, offset, count))
                {
                    m_inner.LogClient(DataTerminatorNotice, 0, DataTerminatorNotice.Length);
                    m_inData = false;
                    m_tailLength = 0;
                }
            }

            public void LogServer(byte[] buffer, int offset, int count)
            {
                m_inner.LogServer(buffer, offset, count);

                string text = Encoding.ASCII.GetString(buffer, offset, count);
                if (text.StartsWith("354 ", StringComparison.Ordinal) || text.Contains("\n354 ", StringComparison.Ordinal))
                {
                    m_inData = true;
                    m_loggedOmittedNotice = false;
                    m_tailLength = 0;
                }
                else if (m_inData)
                {
                    m_inData = false;
                    m_tailLength = 0;
                }
            }

            public void Dispose() => m_inner.Dispose();

            private bool ContainsDataEnd(byte[] buffer, int offset, int count)
            {
                for (int i = 0; i < count; i++)
                {
                    byte b = buffer[offset + i];
                    if (m_tailLength < m_tail.Length)
                    {
                        m_tail[m_tailLength++] = b;
                    }
                    else
                    {
                        Array.Copy(m_tail, 1, m_tail, 0, m_tail.Length - 1);
                        m_tail[^1] = b;
                    }

                    if (m_tailLength == m_tail.Length && m_tail.AsSpan().SequenceEqual(DataEndSequence))
                        return true;
                }

                return false;
            }
        }
    }
}
