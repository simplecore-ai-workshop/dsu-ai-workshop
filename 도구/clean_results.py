# -*- coding: utf-8 -*-
"""Empty every result folder of the practice kit in one run.

Usage:
    python 도구/clean_results.py            list what would be removed
    python 도구/clean_results.py --delete   remove it

A result folder is a folder named 결과. Its .gitkeep file stays, so the empty folder remains.
Nothing outside a result folder is touched. Standard library only.
"""
import os
import shutil
import sys

RESULT_FOLDER = "결과"
KEEP = {".gitkeep"}
SKIP = {".git", "node_modules"}


def result_folders(root):
    found = []
    for folder, names, _files in os.walk(root):
        names[:] = [n for n in names if n not in SKIP]
        if RESULT_FOLDER in names:
            found.append(os.path.join(folder, RESULT_FOLDER))
            names.remove(RESULT_FOLDER)
    return sorted(found)


def entries(folder):
    return sorted(os.path.join(folder, n) for n in os.listdir(folder) if n not in KEEP)


def count_files(path):
    if os.path.isfile(path) or os.path.islink(path):
        return 1
    return sum(len(files) for _folder, _names, files in os.walk(path))


def main(argv):
    delete = "--delete" in argv
    unknown = [a for a in argv if a not in ("--delete",)]
    if unknown:
        print("알 수 없는 옵션입니다: %s" % " ".join(unknown))
        print("사용법: python 도구/clean_results.py [--delete]")
        return 2
    root = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
    total, failed = 0, 0
    for folder in result_folders(root):
        items = entries(folder)
        if not items:
            continue
        print(os.path.relpath(folder, root))
        for path in items:
            files = count_files(path)
            total += files
            label = "%s/ (파일 %d개)" % (os.path.basename(path), files) if os.path.isdir(path) and not os.path.islink(path) else os.path.basename(path)
            if not delete:
                print("  " + label)
                continue
            try:
                if os.path.isdir(path) and not os.path.islink(path):
                    shutil.rmtree(path)
                else:
                    os.remove(path)
                print("  지움: " + label)
            except OSError as error:
                failed += 1
                print("  지우지 못함: %s (%s)" % (label, error))
    if total == 0:
        print("결과 폴더가 모두 비어 있습니다.")
    elif delete:
        print("결과 파일 %d개를 지웠습니다." % total if not failed else "지우지 못한 항목이 %d개 있습니다." % failed)
    else:
        print("결과 파일 %d개가 있습니다. 지우려면 --delete 를 붙여 다시 실행하세요." % total)
    return 1 if failed else 0


if __name__ == "__main__":
    sys.exit(main(sys.argv[1:]))
