// Copyright © 2026 Neil Colvin.
// Licensed under the MIT License. See LICENSE file in the project root for full license information.

using NUnit.Framework;
using System.Text.Json;
using PSTMessageUtility.Outlook;

namespace PSTMessageUtility.Tests;

[TestFixture]
public sealed class SafetyConfigurationTests
{
    [Test]
    public void ConfiguredProtectionAppliesToTheSpecifiedPath()
    {
        string settings = Path.GetTempFileName();
        try
        {
            string custom = Path.ChangeExtension(settings, "pst");
            File.WriteAllText(settings, JsonSerializer.Serialize(new SafetyConfiguration([custom])));

            var policy = SafetyConfiguration.Load(settings).Policy(enableMoves: true);
            Assert.That(policy.IsProtected(custom), Is.True);
            Assert.That(policy.IsProtected(Path.Combine(settings + ".folder", "Outlook.pst")), Is.False);
        }
        finally { File.Delete(settings); }
    }

    [Test]
    public void ExistingEmptyProtectionListStillLoads()
    {
        string settings = Path.GetTempFileName();
        try
        {
            File.WriteAllText(settings, """{"ProtectedPstPaths":[]}""");
            var configuration = SafetyConfiguration.Load(settings);
            Assert.That(configuration.ProtectedPstPaths, Is.Empty);
            Assert.That(configuration.Policy().MovesEnabled, Is.False);
        }
        finally { File.Delete(settings); }
    }

    [Test]
    public void MissingSettingsStartsWithNoProtectedPaths()
    {
        string directory = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N"));
        var configuration = SafetyConfiguration.Load(Path.Combine(directory, "safety.json"));
        Assert.That(configuration.ProtectedPstPaths, Is.Empty);
        Assert.That(configuration.Policy().MovesEnabled, Is.False);
    }
}
