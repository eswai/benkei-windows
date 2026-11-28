using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using Benkei;
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace Benkei.Tests
{
    [TestClass]
    public class NaginataEngineTests
    {
        [TestMethod]
        public void HandleKeyDownUp_Jkl_ProducesExpectedCharacters()
        {
            var engine = new NaginataEngine(LoadRulesFromYaml());

            var characters = new List<string>();
            var keyEvents = new[]
            {
                (KeyCode: GetKeyCode("J"), IsKeyUp: false),
                (KeyCode: GetKeyCode("J"), IsKeyUp: true),
                (KeyCode: GetKeyCode("K"), IsKeyUp: false),
                (KeyCode: GetKeyCode("K"), IsKeyUp: true),
                (KeyCode: GetKeyCode("L"), IsKeyUp: false),
                (KeyCode: GetKeyCode("L"), IsKeyUp: true)
            };

            foreach (var (keyCode, isKeyUp) in keyEvents)
            {
                var actions = isKeyUp ? engine.HandleKeyUp(keyCode) : engine.HandleKeyDown(keyCode);
                characters.AddRange(ExtractOutputs(actions));
            }
            
            Assert.AreEqual("AIU", string.Concat(characters));
        }

        [TestMethod]
        public void ImeOffSingleLetterIsPassedThrough()
        {
            var engine = new NaginataEngine(LoadRulesFromYaml("alphabet.yaml"));
            var events = new[]
            {
                (KeyName: "Q", IsKeyUp: false),
                (KeyName: "Q", IsKeyUp: true)
            };

            Assert.AreEqual("Q", RunEvents(engine, events));
        }

        [TestMethod]
        public void V18ShiftedKanaAndThreeKeyShiftAreAvailable()
        {
            var engine = new NaginataEngine(LoadRulesFromYaml());
            var shiftedKana = new[]
            {
                (KeyName: "Space", IsKeyUp: false),
                (KeyName: "W", IsKeyUp: false),
                (KeyName: "W", IsKeyUp: true),
                (KeyName: "Space", IsKeyUp: true)
            };
            var shiftedEnter = new[]
            {
                (KeyName: "Space", IsKeyUp: false),
                (KeyName: "V", IsKeyUp: false),
                (KeyName: "M", IsKeyUp: false),
                (KeyName: "M", IsKeyUp: true),
                (KeyName: "V", IsKeyUp: true),
                (KeyName: "Space", IsKeyUp: true)
            };

            Assert.AreEqual("NE", RunEvents(engine, shiftedKana));
            Assert.AreEqual("Return", RunEvents(engine, shiftedEnter));
        }

        [TestMethod]
        public void AllBundledYamlRules_HaveValidKeysAndActions()
        {
            var naginataRules = LoadRulesFromYaml("Naginata.yaml");
            var alphabetRules = LoadRulesFromYaml("alphabet.yaml");

            Assert.IsTrue(naginataRules.Count > 0);
            Assert.IsTrue(alphabetRules.Count > 0);

            foreach (var rule in naginataRules.Concat(alphabetRules))
            {
                foreach (var action in rule.Actions)
                {
                    if (action.Kind == NaginataActionType.Tap
                        || action.Kind == NaginataActionType.Press
                        || action.Kind == NaginataActionType.Release)
                    {
                        Assert.IsTrue(
                            VirtualKeyMapper.TryGetKeyCode(action.Value, out _),
                            $"未定義キー名: {action.Value}");
                    }
                }
            }
        }

        [TestMethod]
        public void ConfigLoader_UnknownActionKey_ThrowsInvalidDataException()
        {
            var tempFile = Path.Combine(Path.GetTempPath(), $"benkei_bad_action_{Guid.NewGuid():N}.yaml");
            try
            {
                File.WriteAllText(tempFile, "- mae: []\n  douji: [J]\n  type:\n    - tap: NonExistentKey\n");
                var loader = new NaginataConfigLoader();
                Assert.ThrowsException<InvalidDataException>(() => loader.Load(tempFile));
            }
            finally
            {
                if (File.Exists(tempFile))
                {
                    File.Delete(tempFile);
                }
            }
        }

        [TestMethod]
        public void ConfigLoader_InvalidRepeatValue_ThrowsInvalidDataException()
        {
            var tempFile = Path.Combine(Path.GetTempPath(), $"benkei_bad_repeat_{Guid.NewGuid():N}.yaml");
            try
            {
                File.WriteAllText(tempFile, "- mae: []\n  douji: [J]\n  type:\n    - repeat: maybe\n    - tap: A\n");
                var loader = new NaginataConfigLoader();
                Assert.ThrowsException<InvalidDataException>(() => loader.Load(tempFile));
            }
            finally
            {
                if (File.Exists(tempFile))
                {
                    File.Delete(tempFile);
                }
            }
        }

        [TestMethod]
        public void ContinuousShift_FlushesBothGroupsWithoutEmptyBufferLag()
        {
            var engine = new NaginataEngine(LoadRulesFromYaml());

            // Space押下したまま V (候補が Space+V と Space+V+M の2つ) → K を連続シフト
            engine.HandleKeyDown(GetKeyCode("Space"));
            engine.HandleKeyDown(GetKeyCode("V"));
            engine.HandleKeyUp(GetKeyCode("V"));
            var onKPress = ExtractOutputs(engine.HandleKeyDown(GetKeyCode("K"))).ToList();

            // K押下時点で Space+V (、) と Space+K (も) の両方が即確定しバッファが空になる
            CollectionAssert.AreEqual(new[] { "Comma", "Return", "M", "O" }, onKPress);
            Assert.IsFalse(engine.HasPendingInput);

            engine.HandleKeyUp(GetKeyCode("K"));
            engine.HandleKeyUp(GetKeyCode("Space"));
            Assert.IsFalse(engine.HasPendingInput);
            Assert.AreEqual(0, engine.PressedKeyCount);
        }

        [TestMethod]
        public void ContinuousShift_PartialRelease_SeparatesSpaceVAndSpaceM()
        {
            var engine = new NaginataEngine(LoadRulesFromYaml());

            // Space押下したまま V を離してから M を押すと Return ではなく「、。」になる
            var events = new[]
            {
                (KeyName: "Space", IsKeyUp: false),
                (KeyName: "V", IsKeyUp: false),
                (KeyName: "V", IsKeyUp: true),
                (KeyName: "M", IsKeyUp: false),
                (KeyName: "M", IsKeyUp: true),
                (KeyName: "Space", IsKeyUp: true)
            };

            Assert.AreEqual("CommaReturnPeriodReturn", RunEvents(engine, events));
            Assert.IsFalse(engine.HasPendingInput);
            Assert.AreEqual(0, engine.PressedKeyCount);
        }

        [TestMethod]
        public void AlphabetYaml_MCommaB_ProducesReturnReturnSpace()
        {
            var engine = new NaginataEngine(LoadRulesFromYaml("alphabet.yaml"));
            var events = new[]
            {
                (KeyName: "M", IsKeyUp: false),
                (KeyName: "Comma", IsKeyUp: false),
                (KeyName: "B", IsKeyUp: false),
                (KeyName: "B", IsKeyUp: true),
                (KeyName: "Comma", IsKeyUp: true),
                (KeyName: "M", IsKeyUp: true)
            };

            Assert.AreEqual("ReturnReturnSpace", RunEvents(engine, events));
        }

        [TestMethod]
        public void FourKeySequence_DoesNotFalselyMatchThreeKeyRule()
        {
            var engine = new NaginataEngine(LoadRulesFromYaml());

            // D+F を押したまま J (UpArrow) と無関係なキーが混ざるような4キー入力でも誤結合しないこと
            var events = new[]
            {
                (KeyName: "D", IsKeyUp: false),
                (KeyName: "F", IsKeyUp: false),
                (KeyName: "Y", IsKeyUp: false),
                (KeyName: "Y", IsKeyUp: true),
                (KeyName: "O", IsKeyUp: false),
                (KeyName: "O", IsKeyUp: true),
                (KeyName: "F", IsKeyUp: true),
                (KeyName: "D", IsKeyUp: true)
            };

            // D+F+Y -> Home, 連続シフトで D+F+O -> Delete
            Assert.AreEqual("HomeDelete", RunEvents(engine, events));
            Assert.IsFalse(engine.HasPendingInput);
            Assert.AreEqual(0, engine.PressedKeyCount);
        }

        private static IReadOnlyList<NaginataRule> LoadRulesFromYaml(string fileName = "Naginata.yaml")
        {
            var configPath = Path.Combine(GetSolutionRoot(), fileName);
            Assert.IsTrue(File.Exists(configPath), $"Expected Naginata.yaml at '{configPath}'.");

            var loader = new NaginataConfigLoader();
            return loader.Load(configPath);
        }

        private static string RunEvents(NaginataEngine engine, IEnumerable<(string KeyName, bool IsKeyUp)> events)
        {
            var outputs = new List<string>();
            foreach (var keyEvent in events)
            {
                var keyCode = GetKeyCode(keyEvent.KeyName);
                var actions = keyEvent.IsKeyUp
                    ? engine.HandleKeyUp(keyCode)
                    : engine.HandleKeyDown(keyCode);
                outputs.AddRange(ExtractOutputs(actions));
            }

            return string.Concat(outputs);
        }

        private static IEnumerable<string> ExtractOutputs(IEnumerable<NaginataAction> actions)
        {
            return actions?
                       .Where(action => action.Kind == NaginataActionType.Character || action.Kind == NaginataActionType.Tap)
                       .Select(action => action.Value)
                   ?? Enumerable.Empty<string>();
        }

        private static string GetSolutionRoot()
        {
            var baseDirectory = AppDomain.CurrentDomain.BaseDirectory;
            return Path.GetFullPath(Path.Combine(baseDirectory, "..", "..", "..", ".."));
        }

        private static int GetKeyCode(string keyName)
        {
            if (!VirtualKeyMapper.TryGetKeyCode(keyName, out var keyCode))
            {
                Assert.Fail($"Missing virtual key mapping for '{keyName}'.");
            }

            return keyCode;
        }
    }
}
