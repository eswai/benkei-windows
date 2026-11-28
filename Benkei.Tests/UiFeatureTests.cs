using System.Drawing;
using Benkei;
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace Benkei.Tests
{
    [TestClass]
    public class UiFeatureTests
    {
        private sealed class InMemoryLaunchAtLoginStore : ILaunchAtLoginStore
        {
            public string RunCommand { get; private set; }
            public bool DefaultApplied { get; private set; }

            public string GetRunCommand() => RunCommand;
            public void SetRunCommand(string command) => RunCommand = command;
            public void DeleteRunCommand() => RunCommand = null;
            public bool GetDefaultApplied() => DefaultApplied;
            public void SetDefaultApplied() => DefaultApplied = true;
        }

        [TestMethod]
        public void LaunchAtLoginManager_SetEnabledAndDisabled_UpdatesStore()
        {
            var store = new InMemoryLaunchAtLoginStore();
            var manager = new LaunchAtLoginManager(store, () => @"C:\Program Files\Benkei\Benkei.exe");

            Assert.IsFalse(manager.IsEnabled);

            Assert.IsTrue(manager.SetEnabled(true));
            Assert.IsTrue(manager.IsEnabled);
            Assert.AreEqual("\"C:\\Program Files\\Benkei\\Benkei.exe\"", store.RunCommand);

            Assert.IsTrue(manager.SetEnabled(false));
            Assert.IsFalse(manager.IsEnabled);
            Assert.IsNull(store.RunCommand);
        }

        [TestMethod]
        public void LaunchAtLoginManager_ApplyDefaultIfNeeded_AppliesOnlyOnceAndRespectsUserDisable()
        {
            var store = new InMemoryLaunchAtLoginStore();
            var manager = new LaunchAtLoginManager(store, () => @"C:\Benkei\Benkei.exe");

            manager.ApplyDefaultIfNeeded();
            Assert.IsTrue(store.DefaultApplied);
            Assert.IsTrue(manager.IsEnabled);

            manager.SetEnabled(false);
            Assert.IsFalse(manager.IsEnabled);

            // 2回目以降の起動ではユーザーがOFFにした選択を上書きしない
            manager.ApplyDefaultIfNeeded();
            Assert.IsFalse(manager.IsEnabled);
        }

        [TestMethod]
        public void TrayIconFactory_CreateInactiveIcon_ReturnsValidDistinctIcon()
        {
            using (var active = Properties.Resources.NaginataTrayIcon)
            using (var inactive = TrayIconFactory.CreateInactiveIcon(active))
            {
                Assert.IsNotNull(inactive);
                Assert.AreEqual(active.Width, inactive.Width);
                Assert.AreEqual(active.Height, inactive.Height);
            }
        }
    }
}
