#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""离线测试:python tests/test_collector.py"""
import sys
import tempfile
import zipfile
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
from collector import demo_data, load_roster, match_submissions, write_outputs

ROOT = Path(__file__).resolve().parent.parent


def main():
    students = load_roster(ROOT / "examples" / "花名册示例.csv")
    assert len(students) == 10, students
    assert students[0].sid == "2024010101" and students[0].name == "张小明"

    students, subs = demo_data()
    r = match_submissions(students, subs)
    # 已交 6 人:张小明/李小红/王小刚/刘小梅(无主题)/陈小强(重复取最新)/杨小丽
    assert len(r.submitted) == 6, r.submitted.keys()
    assert "修改版" in r.submitted["2024010105"].filename
    assert len(r.duplicates) == 1
    # 待确认 2 份:周小杰学号写错、报告.pdf 无法识别
    assert len(r.pending) == 2, r.pending
    assert any("学号写错" in why for _, why in r.pending)
    # 未交 4 人:周小杰/吴小敏/郑小磊/孙小雪
    assert [s.name for s in r.missing] == ["周小杰", "吴小敏", "郑小磊", "孙小雪"]

    with tempfile.TemporaryDirectory() as td:
        txt, xlsx, zp = write_outputs(students, r, "实验8", td)
        assert "已交 6/10 人" in txt.read_text(encoding="utf-8")
        assert xlsx.exists() and xlsx.stat().st_size > 0
        names = zipfile.ZipFile(zp).namelist()
        assert len(names) == 6, names
        assert "2024010101-张小明-实验8.pdf" in names
    print("全部测试通过")


if __name__ == "__main__":
    main()
