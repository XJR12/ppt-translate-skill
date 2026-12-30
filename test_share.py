"""End-to-end tests against a freshly exported skill; no network or Office required."""
from concurrent.futures import ThreadPoolExecutor
import json
import os
from pathlib import Path
import shutil
import subprocess
import sys
import tempfile
import unittest
import zipfile

from PIL import Image

ROOT = Path(__file__).resolve().parent
sys.path.insert(0, str(ROOT / "ppt-translate/scripts/engine"))
from selftest import fixture
from flow import read, save, digest
from slides import A, xml


class Sharing(unittest.TestCase):
    def setUp(self):
        tmp = tempfile.TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        self.root = Path(tmp.name)
        self.home = self.root / "用户 甲"
        self.home.mkdir()
        self.work = self.home / "项目" / "课程 1"
        self.out = self.home / "交付" / self.work.name
        self.inputs = self.root / "课件"
        self.inputs.mkdir()
        self.src = self.inputs / "lecture.pptx"
        fixture(self.src)
        self.png = self.root / "PNG"
        self.page("unit01")
        package = self.root / "skill.zip"
        self.call(ROOT / "manage.py", "export", "--output", package)
        with zipfile.ZipFile(package) as z:
            self.assertIsNone(z.testzip())
            for name in z.namelist():
                self.assertTrue(name.startswith("ppt-translate/"))
                self.assertIn(Path(name).suffix, {".md", ".yaml", ".py", ".cmd", ".ps1", ".txt", ".tsv"})
                self.assertNotIn(str(Path.home()), z.read(name).decode("utf8"))
            z.extractall(self.home)
        self.prepare = self.home / "ppt-translate/scripts/prepare.py"
        self.call(self.prepare, self.work, "--output", self.out, "--zh", "SimSun",
                  "--en", "Calibri", "--save-profile", self.home / "偏好.md")
        self.job = self.work / "jobs/unit01"

    def page(self, key):
        path = self.png / key
        path.mkdir(parents=True)
        Image.new("RGB", (1200, 900), "white").save(path / "1.png")

    def call(self, *args, fail=False):
        env = dict(os.environ, HOME=str(self.home), USERPROFILE=str(self.home),
                   CODEX_HOME=str(self.home / "codex home"), PYTHONDONTWRITEBYTECODE="1")
        result = subprocess.run([sys.executable, "-X", "utf8", *map(str, args)], cwd=self.root,
                                env=env, capture_output=True, encoding="utf8")
        self.assertEqual(result.returncode != 0, fail, (args, result.stdout, result.stderr))
        return result.stdout + result.stderr

    def cli(self, *args, **kw):
        return self.call(self.work / "ppt.py", *args, **kw)

    def batch(self, *extra, fail=False):
        return self.cli("batch", self.inputs, *extra, "--images-root", self.png,
                        "--stage", "准备", "--by", "本地主管", fail=fail)

    def test_independent_install_and_preferences(self):
        prefs = self.home / "偏好.md"
        self.call(self.prepare, "--doctor")
        self.call(self.prepare, "续课", "--profile", prefs)
        config = read(self.work.parent / "续课/project.json")
        self.assertEqual(Path(config["output"]), self.out.parent / "续课")
        self.assertEqual(config["zh"], "SimSun")
        same = self.home / "shared.md"
        self.call(self.prepare, self.home / "work", "--output", self.home / "out", "--save-profile", same)
        self.call(self.prepare, "new", "--profile", same)
        self.assertEqual(Path(read(self.home / "new/work/project.json")["output"]), self.home / "new/outputs")
        self.call(self.prepare, "../越界", "--profile", prefs, fail=True)
        self.call(self.prepare, self.work, fail=True)
        self.home = self.root / "User B"
        self.home.mkdir()
        self.call(ROOT / "manage.py", "install")
        self.call(ROOT / "manage.py", "install")
        installed = self.home / "codex home/skills/ppt-translate"
        self.work = self.home / "local job"
        self.call(installed / "scripts/prepare.py", self.work, "--output", self.home / "out")
        self.batch()
        self.assertTrue((self.work / "jobs/unit01/manifest.json").exists())
        self.assertFalse(list(self.home.glob("*.md")))
        self.assertNotIn("用户 甲", (self.work / "project.json").read_text("utf8"))
        save(installed / "SKILL.md", "用户自定义")
        self.call(ROOT / "manage.py", "install", fail=True)
        self.assertEqual((installed / "SKILL.md").read_text("utf8"), "用户自定义")

    def test_recursive_batch_restart(self):
        sub = self.inputs / "章节 2"
        sub.mkdir()
        fixture(sub / self.src.name)
        fixture(sub / "~$lock.pptx")
        fixture(sub / "已交（中文版）.PPTX")
        fixture(sub / "样稿.pptx")
        self.batch(self.src, "--exclude", sub / "样稿.pptx", fail=True)
        self.assertEqual(len(read(self.work / "batch.json")["decks"]), 2)
        first = self.job / "manifest.json"
        before = digest(first)
        self.assertFalse((self.work / "jobs/unit02").exists())
        self.cli("claim", "T", "alpha", "unit01", "T01")
        answer = self.job / "T01/answer.json"
        save(answer, dict(read(answer), T0001="概览"))
        self.page("unit02")
        self.cli("batch", "--resume", "--images-root", self.png)
        self.assertEqual(digest(first), before)
        self.assertTrue((self.work / "jobs/unit02/manifest.json").exists())
        self.assertIn("alpha", self.cli("status", "unit01"))
        self.cli("release", "unit01/T01", "alpha")
        self.cli("claim", "T", "next", "unit01", "T01")
        self.assertEqual(read(answer)["T0001"], "概览")
        self.src.write_bytes(b"changed")
        self.cli("batch", "--resume", "--images-root", self.png, fail=True)
        self.assertEqual(digest(first), before)

    def test_stage_boundaries_and_sample(self):
        for options in [[], ["--stage", "准备"], ["--stage", "审核", "--by", "a"],
                        ["--stage", "样稿", "--by", "a"]]:
            self.cli("batch", self.src, *options, fail=True)
        self.assertFalse((self.work / "batch.json").exists())
        self.cli("batch", self.src, "--stage", "样稿", "--scope", "第1页标题", "--by", "a", "--plan")
        self.assertFalse(self.job.exists())
        self.cli("batch", "--resume", "--images-root", self.png)
        self.cli("claim", "T", "a", fail=True)
        self.cli("claim", "T", "a", "unit01", fail=True)
        self.assertFalse(list(self.job.glob("*/owner.txt")))
        save(self.job / "tune.json", dict(overrides={"1.1.1": "概览"}, sizes={}, labels={}))
        self.cli("preview", "unit01")
        with zipfile.ZipFile(self.job / "preview/draft.pptx") as z:
            slide = xml(z.read("ppt/slides/slide8.xml"))
            self.assertEqual([t.text for t in slide.iter(A+"t")][:2], ["概览", "Overview"])
            self.assertEqual(slide.find(".//"+A+"ea").get("typeface"), "SimSun")
            self.assertEqual(slide.find(".//"+A+"latin").get("typeface"), "Calibri")
        self.cli("build", "unit01", fail=True)
        self.assertFalse(self.out.exists())
        self.assertFalse(list(self.job.glob("*/done.json")))

    def test_parallel_and_external_return(self):
        self.batch()
        self.assertFalse(list(self.job.glob("*/owner.txt")))
        def translate(kind):
            code = kind + "01"
            task = "unit01/" + code
            self.cli("claim", kind, kind, "unit01", code)
            if kind == "I":
                save(self.job / code / "answer.json", {"1": "留：只有正文"})
                self.cli("submit", task, kind)
            else:
                self.cli("handoff", task, kind, self.root / "send")
        with ThreadPoolExecutor(2) as pool:
            list(pool.map(translate, "TI"))
        copy = self.root / "other computer"
        shutil.copytree(self.root / "send", copy)
        receive = ("receive", "unit01/T01", "T", copy)
        original = digest(self.job / "T01/answer.json")
        self.cli(*receive, fail=True)
        save(copy / "answer.json", dict(T0001="概览", T0002="⟦1⟧面积单位 m⟦2⟧2",
                                         T0003="= 长 × 宽", T0004="保留：缩写"))
        ticket = read(copy / "ticket.json")
        for field in ["task", "sha256", "input", "worker", "baseline"]:
            save(copy / "ticket.json", {**ticket, field: "wrong"})
            self.cli(*receive, fail=True)
        save(copy / "ticket.json", ticket)
        save(copy / "input.jsonl", "changed")
        self.cli(*receive, fail=True)
        shutil.copyfile(self.root / "send/input.jsonl", copy / "input.jsonl")
        notes = self.job / "T01/notes.md"
        save(notes, "本地变更")
        self.cli(*receive, fail=True)
        self.assertEqual(digest(self.job / "T01/answer.json"), original)
        save(notes, "")
        save(copy / "notes.md", "已核对")
        self.cli(*receive)
        self.assertFalse((self.job / "T01/done.json").exists())
        self.assertEqual(notes.read_text("utf8"), "已核对")
        self.cli("check", "unit01/T01")
        self.cli("submit", "unit01/T01", "T")
        self.cli(*receive, fail=True)
        self.assertFalse((self.job / "review").exists())
        self.cli("build", "unit01")
        draft = self.job / "review/draft.pptx"
        before = digest(draft)
        self.call(self.work / "audit.py", self.src, draft, "--labels", "0")
        self.assertEqual(digest(draft), before)
        self.assertFalse(self.out.exists())
        self.assertFalse((self.job / "review/acceptance.md").exists())

    def test_mixed_text_math_and_emphasis(self):
        with zipfile.ZipFile(self.src) as z:
            parts = {name: z.read(name) for name in z.namelist()}
        page = "ppt/slides/slide8.xml"
        math = '<m:oMath xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"><m:r><m:t>x=42</m:t></m:r></m:oMath>'
        parts[page] = parts[page].replace(b"<a:t>Overview</a:t></a:r>",
            ('<a:rPr b="1"/><a:t>Overview 示例 5%</a:t></a:r>' + math).encode(), 1)
        mixed = self.root / "mixed.pptx"
        with zipfile.ZipFile(mixed, "x") as z:
            for name, data in parts.items():
                z.writestr(name, data)
        self.cli("init", "unit01", mixed, "--images", self.png / "unit01")
        save(self.job / "tune.json", dict(overrides={"1.1.1": "概览 示例 5%"}, sizes={}, labels={}))
        self.cli("preview", "unit01")
        with zipfile.ZipFile(self.job / "preview/draft.pptx") as z:
            slide = xml(z.read(page))
            self.assertEqual(slide.find(".//"+A+"rPr").get("b"), "1")
            self.assertEqual(slide.find(".//"+A+"t").text, "概览 示例 5%")
            self.assertEqual(slide.find(".//{*}oMath/{*}r/{*}t").text, "x=42")

    def test_external_legacy_copy(self):
        old = self.root / "old.ppt"
        old.write_bytes(b"synthetic legacy placeholder")
        copies = self.root / "converted"
        copies.mkdir()
        shutil.copyfile(self.src, copies / "unit01.pptx")
        self.cli("batch", old, self.src, "--stage", "翻译", "--by", "test",
                 "--converted-root", copies, "--images-root", self.png, "--plan")
        data = read(self.work / "batch.json")
        key = next(k for k,v in data["decks"].items() if v["file"].endswith(".ppt"))
        if key != "unit01":
            (copies / "unit01.pptx").rename(copies / (key + ".pptx"))
        self.page("unit02")
        self.cli("batch", "--resume", "--converted-root", copies, "--images-root", self.png)
        m = read(self.work / "jobs" / key / "manifest.json")
        self.assertEqual(m["sha256"], digest(self.src))
        self.assertEqual(m["legacy_sha256"], digest(old))
        old.write_bytes(b"modified")
        self.cli("preview", key, fail=True)


if __name__ == "__main__":
    unittest.main(verbosity=2)
