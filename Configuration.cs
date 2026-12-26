// Copyright © 2016-2022  ASM-SW
//asmeyers@outlook.com  https://github.com/asm-sw
using System;
using System.IO;
using System.Security;
using System.Windows;
using System.Xml.Serialization;

namespace EmailWithAttachedFile
{
    /// <summary>
    /// This class is used to store user input between runs.  The Password is not stored.
    /// </summary>
    [Serializable]
    public class ConfigurationEmailWAF
    {
        public string FromEmail { get; set; }
        public string SmtpServer { get; set; }
        public int SmtpPort { get; set; }
        public bool SmtpEnabledSSL { get; set; }
        public string TemplateFileName { get; set; }
        public string InputFileName { get; set; }
        public string AdditionEmailAddressFileName { get; set; }
        public string MailSubject { get; set; }
        public string TenantId { get; set; } = string.Empty;
        public string ClientId { get; set; } = string.Empty;
        public string EmailAddress { get; set; } = string.Empty;
        public string EmailAuthor { get; set; } = string.Empty;

        [XmlIgnore]
        public SecureString Password { get; set; }

        [XmlIgnore]
        public string ConfigFileName { get; set; }              // name of file containing configuration information

        public ConfigurationEmailWAF()
        {
            string appData = Environment.GetEnvironmentVariable("APPDATA");
            string dataDir = Path.Combine(appData, "DonorStatement");
            if (!Directory.Exists(dataDir))
                Directory.CreateDirectory(dataDir);
            ConfigFileName = Path.Combine(dataDir, "ConfigurationEamilWithAttachment.xml");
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
                return true;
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
            return true;
        }

    }
}
