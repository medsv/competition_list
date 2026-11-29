"""CLI проверки формата заявки на закупку."""

import argparse
import sys
from pathlib import Path

from .core import verify
from .logging_setup import setup_logging, shutdown_logging


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        prog="purchase_request",
        description="Проверка заявки на закупку на соответствие формату (п.1 ТЗ)",
    )
    parser.add_argument("application", type=Path, help="Имя файла заявки (обязательный)")
    parser.add_argument(
        "--log",
        type=Path,
        default=None,
        metavar="PATH",
        help="Папка для лог-файлов (по умолчанию — папка заявки)",
    )
    parser.add_argument(
        "--out",
        type=Path,
        default=None,
        metavar="PATH",
        help="Папка для сохранения заявки (по умолчанию — папка заявки)",
    )
    return parser


def main(argv: list[str] | None = None) -> int:
    args = build_parser().parse_args(argv)

    logger, log_path = setup_logging(args.application, args.log)
    logger.info("Лог-файл: %s", log_path)

    try:
        result = verify(args.application, logger, out_dir=args.out)
    finally:
        shutdown_logging()

    return 0 if result.success else 1


if __name__ == "__main__":
    sys.exit(main())
