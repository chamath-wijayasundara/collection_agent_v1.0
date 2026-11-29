"""CLI: python -m collections_agent.run [options]"""
from __future__ import annotations

import argparse
import logging
import os
from datetime import date
from pathlib import Path

from dotenv import load_dotenv

from .config import Settings
from .pipeline import run


def main(argv: list[str] | None = None) -> int:
    load_dotenv()
    p = argparse.ArgumentParser(description="Collections email automation (TEST_MODE by default)")
    p.add_argument("--input", type=Path, default=Settings.input_path)
    p.add_argument("--inbox", type=Path, default=Settings.inbox_path)
    p.add_argument("--out", type=Path, default=Settings.output_dir)
    p.add_argument("--state", type=Path, default=Settings.state_dir)
    p.add_argument("--as-of", type=date.fromisoformat, default=None, help="override Controls!B2 (YYYY-MM-DD)")
    p.add_argument("--analyzer", choices=["auto", "llm", "agent", "rules"], default="auto")
    p.add_argument("--model", default=os.getenv("COLLECTIONS_MODEL", "gpt-6-luna"))
    p.add_argument("--escalation-review-amount", type=float, default=None)
    p.add_argument("--no-credit-review", action="store_true", help="do not force review for customers with open credit memos")
    p.add_argument("--fresh", action="store_true", help="ignore the send log (re-send everything; test runs)")
    p.add_argument("-v", "--verbose", action="store_true")
    args = p.parse_args(argv)
    logging.basicConfig(level=logging.INFO if args.verbose else logging.WARNING, format="%(levelname)s %(name)s: %(message)s")
    for noisy in ("httpx", "openai", "httpcore"):
        logging.getLogger(noisy).setLevel(logging.WARNING)

    cfg = Settings(input_path=args.input, inbox_path=args.inbox, output_dir=args.out, state_dir=args.state,
                   as_of=args.as_of, analyzer=args.analyzer, model=args.model,
                   escalation_review_amount=args.escalation_review_amount,
                   review_on_open_credit=not args.no_credit_review)
    result = run(cfg, fresh=args.fresh)
    width = max(len(k) for k in result.summary)
    for k, v in result.summary.items():
        print(f"{k:<{width}}  {v}")
    print(f"\nresults: {result.workbook}\naudit:   {result.out_dir / 'audit.jsonl'}\noutbox:  {result.out_dir / 'outbox'}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
