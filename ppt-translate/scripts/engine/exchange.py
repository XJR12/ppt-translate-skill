"""Optional offline handoff of one claimed, complete packet. No network access."""
import shutil
from pathlib import Path

import flow


def parser(sub):
    for name, help_text in (("handoff", "导出已领取包的最小答卷副本"),
                            ("receive", "核对异机回包，导入后仍须在主工作区提交")):
        p = sub.add_parser(name, help=help_text)
        p.add_argument("task")
        p.add_argument("worker")
        p.add_argument("folder", type=Path)


def ticket(p, m, worker):
    flow.require(flow.state(p) == "进行中" and flow.owner(p) == flow.valid(worker),
                 "请先核对主工作区的领包人及状态")
    flow.source(p.parent, m)
    expected = m["tasks"][p.name]["input"]
    flow.require(flow.digest(p / "input.jsonl") == expected, "主工作区包原文变化")
    return dict(task=p.parent.name + "/" + p.name, worker=worker, sha256=m["sha256"],
                original=m.get("legacy_sha256", m["sha256"]), input=expected,
                baseline=flow.checksum(p))


def run(args):
    p, m = flow.taskpath(args.task)
    folder = args.folder.expanduser().resolve()
    flow.require(not folder.is_relative_to(flow.JOBS), "请在 jobs 以外单独交接")
    expected = ticket(p, m, args.worker)
    if args.action == "handoff":
        folder.mkdir(parents=True, exist_ok=False)
        for name in ("input.jsonl", "answer.json", "notes.md"):
            shutil.copyfile(p / name, folder / name)
        flow.require(flow.checksum(folder) == expected["baseline"], "导出期间答卷变化，请重新导出")
        flow.save(folder / "ticket.json", expected)
        print("已准备副本。按授权另附必要原页、术语和说明。", folder)
        return

    flow.require(flow.read(folder / "ticket.json") == expected, "原件、包号、输入、领取人或本地答卷版本不符")
    flow.require(flow.digest(folder / "input.jsonl") == expected["input"], "返回包原文不符")
    answers = flow.taskdata(p, m, answer_path=folder / "answer.json")
    notes = (folder / "notes.md").read_text("utf-8-sig")
    current = flow.read(p / "answer.json")
    flow.require(all(v == "" or answers[k] == v for k, v in current.items()),
                 "已有译文冲突，请主管在独立目录逐项核对")
    flow.require(notes.startswith((p / "notes.md").read_text("utf-8-sig")),
                 "请保留原有记录并追加疑点")
    flow.require(ticket(p, m, args.worker) == expected, "导入时本地包已变化")
    backup = p / ("before-" + flow.uuid.uuid4().hex)
    backup.mkdir()
    for name in ("answer.json", "notes.md"):
        shutil.copyfile(p / name, backup / name)
    flow.save(p / "answer.json", answers)
    flow.save(p / "notes.md", notes)
    print(args.task, "已导入，未提交。请对照原页，执行 check、submit。原答卷备份", backup)
