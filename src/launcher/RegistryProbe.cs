using System;
using System.Collections.Generic;
using System.IO;
using System.Security;
using Microsoft.Win32;

namespace Mtkm.Launcher
{
    /// <summary>
    /// Thin, null-safe reads of the registry.
    ///
    /// Every method treats "key missing", "value missing" and "access denied" as
    /// the same answer (null / empty / the caller's default), because the launcher
    /// must work under a locked-down policy: an unreadable key means the launcher
    /// cannot see that fact, not that the machine is broken.
    ///
    /// The view is specified explicitly. On 64-bit Windows Office is installed in
    /// one view only, and an AnyCPU process that let the OS pick could miss it.
    /// </summary>
    internal static class RegistryProbe
    {
        public static RegistryKey OpenKey(RegistryHive hive, RegistryView view, string subKeyPath)
        {
            RegistryKey baseKey = null;
            try
            {
                baseKey = RegistryKey.OpenBaseKey(hive, view);
                return baseKey.OpenSubKey(subKeyPath);
            }
            catch (PlatformNotSupportedException)
            {
                // Only on a 32-bit OS when Registry64 was asked for; the caller
                // that wants a fallback uses RegistryView.Default explicitly.
                return null;
            }
            catch (SecurityException)
            {
                return null;
            }
            catch (UnauthorizedAccessException)
            {
                return null;
            }
            catch (ArgumentException)
            {
                return null;
            }
            finally
            {
                if (baseKey != null)
                {
                    baseKey.Dispose();
                }
            }
        }

        /// <summary>
        /// Reads a REG_SZ value; valueName null reads the key's default value.
        /// </summary>
        public static string ReadString(RegistryHive hive, RegistryView view, string subKeyPath, string valueName)
        {
            using (RegistryKey key = OpenKey(hive, view, subKeyPath))
            {
                return ReadString(key, valueName);
            }
        }

        public static string ReadString(RegistryKey key, string valueName)
        {
            if (key == null)
            {
                return null;
            }
            try
            {
                object value = key.GetValue(valueName);
                if (value == null)
                {
                    return null;
                }
                string text = value as string;
                if (text != null)
                {
                    return text;
                }
                return Convert.ToString(value);
            }
            catch (IOException)
            {
                return null;
            }
            catch (SecurityException)
            {
                return null;
            }
            catch (UnauthorizedAccessException)
            {
                return null;
            }
        }

        /// <summary>
        /// Reads a REG_DWORD; an absent value or a different type yields the
        /// supplied default.
        /// </summary>
        public static int ReadDword(RegistryHive hive, RegistryView view, string subKeyPath, string valueName, int defaultValue)
        {
            using (RegistryKey key = OpenKey(hive, view, subKeyPath))
            {
                if (key == null)
                {
                    return defaultValue;
                }
                try
                {
                    object value = key.GetValue(valueName);
                    if (value is int)
                    {
                        return (int)value;
                    }
                    return defaultValue;
                }
                catch (IOException)
                {
                    return defaultValue;
                }
                catch (SecurityException)
                {
                    return defaultValue;
                }
                catch (UnauthorizedAccessException)
                {
                    return defaultValue;
                }
            }
        }

        public static string[] SubKeyNames(RegistryHive hive, RegistryView view, string subKeyPath)
        {
            return SubKeyNames(hive, view, subKeyPath, null);
        }

        public static string[] SubKeyNames(RegistryHive hive, RegistryView view, string subKeyPath, string subPrefix)
        {
            List<string> names = new List<string>();
            using (RegistryKey key = OpenKey(hive, view, subKeyPath))
            {
                if (key == null)
                {
                    return names.ToArray();
                }
                try
                {
                    string[] raw = key.GetSubKeyNames();
                    foreach (string name in raw)
                    {
                        if (subPrefix == null || name.StartsWith(subPrefix, StringComparison.OrdinalIgnoreCase))
                        {
                            names.Add(name);
                        }
                    }
                }
                catch (IOException)
                {
                }
                catch (SecurityException)
                {
                }
                catch (UnauthorizedAccessException)
                {
                }
            }
            return names.ToArray();
        }
    }
}
