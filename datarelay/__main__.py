"""Command-line entry point."""
from __future__ import annotations
import argparse
from pathlib import Path
import shutil
import sys
from . import __version__
from .core import DataError, ingest, summarize
from .output import export_all


def main(argv=None):
    parser=argparse.ArgumentParser(description='Validate CSV/XLSX sales rows, retain audit, export clean workbook and HTML report.')
    parser.add_argument('input',type=Path,help='Original CSV or XLSX file; never modified')
    parser.add_argument('--output-dir','-o',required=True,type=Path,help='New output directory (must not already exist)')
    parser.add_argument('--date-format',choices=['iso','dmy','mdy'],default='iso',help='ISO always accepted; allow DMY or MDY only explicitly')
    parser.add_argument('--sheet',help='Exact XLSX sheet name (required if workbook has multiple sheets)')
    parser.add_argument('--strict',action='store_true',help='Exit 3 when any rows require review, after writing all reports')
    parser.add_argument('--version',action='version',version=__version__)
    args=parser.parse_args(argv)
    created=False
    out=args.output_dir
    try:
        result=ingest(args.input,args.date_format,args.sheet)
        summary=summarize(result)
        # Exclusive directory creation: cannot overwrite a previous report or input path.
        out.mkdir(parents=False,exist_ok=False)
        created=True
        export_all(result,summary,out)
    except (DataError,OSError,ValueError) as e:
        if created:shutil.rmtree(out,ignore_errors=True)
        print(f'Error: {e}',file=sys.stderr)
        return 2
    except Exception as e:
        if created:shutil.rmtree(out,ignore_errors=True)
        print(f'Error: unexpected {type(e).__name__}; verify file structure and dependencies.',file=sys.stderr)
        return 2
    print(f'Records: {summary["source_records"]} | Accepted: {summary["accepted_records"]} | Review: {summary["review_records"]}')
    print(f'Net sales: IDR {summary["totals"]["net"]:,}')
    print(f'Reports created: {out}')
    return 3 if args.strict and summary['review_records'] else 0


if __name__=='__main__':
    raise SystemExit(main())
