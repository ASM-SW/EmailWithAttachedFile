// Copyright © 2016-2027  ASM-SW
//asm-sw@outlook.com  https://github.com/asm-sw

using System;
using System.IO;
using System.Windows;
using System.Xml.Serialization;

namespace EmailWithAttachedFile
{
    /// <summary>
    /// This class is used to store user input between runs.
    /// </summary>
    [Serializable]
    public class ConfigurationEmailWAF
    {
        private const string DefaultSmtpServer = "smtp.office365.com";
        private const int DefaultSmtpPort = 587;
        private static readonly string[] DefaultSmtpScopes = ["https://outlook.office.com/SMTP.Send", "offline_access"];

        public string FromEmail { get; set; }
        public string SmtpServer { get; set; } = DefaultSmtpServer;
        public int SmtpPort { get; set; } = DefaultSmtpPort;
        public string[] SmtpScopes { get; set; } = [.. DefaultSmtpScopes];
        public string TemplateFileName { get; set; }
        public string InputFileName { get; set; }
        public string MailSubject { get; set; }
        public string TenantId { get; set; } = string.Empty;
        public string ClientId { get; set; } = string.Empty;

        [XmlIgnore]
        public string ConfigFileName { get; set; }              // name of file containing configuration information

        public ConfigurationEmailWAF()
        {
            string appData = Environment.GetEnvironmentVariable("APPDATA");
            string dataDir = Path.Combine(appData, "EmailWithAttachedFile");
            if (!Directory.Exists(dataDir))
                Directory.CreateDirectory(dataDir);
            ConfigFileName = Path.Combine(dataDir, "ConfigurationEmailWithAttachment.xml");
        }




        private void ApplyDefaults()
        {
            if (string.IsNullOrWhiteSpace(SmtpServer))
                SmtpServer = DefaultSmtpServer;
            if (SmtpPort <= 0)
                SmtpPort = DefaultSmtpPort;
            if (SmtpScopes is null || SmtpScopes.Length == 0)
                SmtpScopes = [.. DefaultSmtpScopes];
        }

        public bool Serialize(string fileName)
        {
            try
            {
                using TextWriter writer = new StreamWriter(fileName);
                XmlSerializer ser = new(typeof(ConfigurationEmailWAF));
                ser.Serialize(writer, this);
            }
            catch (Exception ex)
            {
                MessageBox.Show("Error: " + ex.ToString());
            }
            return true;
        }

#pragma warning disable CA5369
        public static bool DeSerialize(string fileName, ref ConfigurationEmailWAF cfg)
        {
            if (!File.Exists(fileName))
            {
                cfg ??= new ConfigurationEmailWAF();
                cfg.ApplyDefaults();
                return true;
            }
            try
            {
                using FileStream fileStream = new(fileName, FileMode.Open);
                XmlSerializer ser = new(typeof(ConfigurationEmailWAF));
                cfg = (ConfigurationEmailWAF)ser.Deserialize(fileStream);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.ToString());
            }
            cfg ??= new ConfigurationEmailWAF();
            cfg.ApplyDefaults();
            return true;
        }

    }
}
