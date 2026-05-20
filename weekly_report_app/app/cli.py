from __future__ import annotations

import argparse
from pathlib import Path

from weekly_report_app.core.manifest import create_week, create_year_week_folders, sync_week_folder_files, add_file_to_week, list_weeks, ensure_config_files
from weekly_report_app.core.processor import process_week, process_all_weeks, build_master_all_weeks


def main():
    parser = argparse.ArgumentParser(description="AMT weekly retailer report processor CLI")
    parser.add_argument("--master", default=".", help="Top-level master folder")
    sub = parser.add_subparsers(dest="cmd", required=True)
    p_init = sub.add_parser("init")
    p_create = sub.add_parser("create-week")
    p_create.add_argument("year", type=int)
    p_create.add_argument("week", type=int)
    p_year = sub.add_parser("create-year-folders")
    p_year.add_argument("year", type=int)
    p_year.add_argument("--weeks", type=int, default=54)
    p_sync = sub.add_parser("sync-week")
    p_sync.add_argument("week_id")
    p_add = sub.add_parser("add-file")
    p_add.add_argument("week_id")
    p_add.add_argument("file")
    p_add.add_argument("retailer")
    p_add.add_argument("report_type")
    p_proc = sub.add_parser("process-week")
    p_proc.add_argument("week_id")
    sub.add_parser("process-all")
    sub.add_parser("build-master")
    sub.add_parser("list-weeks")
    args = parser.parse_args()
    master = Path(args.master).resolve()
    if args.cmd == "init":
        ensure_config_files(master)
        print(f"Initialized {master}")
    elif args.cmd == "create-week":
        print(create_week(master, args.year, args.week).to_dict())
    elif args.cmd == "create-year-folders":
        print(create_year_week_folders(master, args.year, args.weeks))
    elif args.cmd == "sync-week":
        print(sync_week_folder_files(master, args.week_id, auto_tag=True))
    elif args.cmd == "add-file":
        print(add_file_to_week(master, args.week_id, Path(args.file), args.retailer, args.report_type).to_dict())
    elif args.cmd == "process-week":
        sync_week_folder_files(master, args.week_id, auto_tag=True)
        result = process_week(master, args.week_id, progress=print)
        print(result)
    elif args.cmd == "process-all":
        for result in process_all_weeks(master, progress=print):
            print(result)
    elif args.cmd == "build-master":
        print(build_master_all_weeks(master, progress=print))
    elif args.cmd == "list-weeks":
        print("\n".join(list_weeks(master)))


if __name__ == "__main__":
    main()
