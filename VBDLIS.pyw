"""Mở giao diện chung của Bắc Lũng, Việt Yên và Nghĩa Phương."""
import argparse

from desktop.server import AREAS, main


if __name__ == "__main__":
    parser = argparse.ArgumentParser(allow_abbrev=False)
    parser.add_argument("area", choices=AREAS, nargs="?", default="bac-lung")
    parser.add_argument("--test", action="store_true", help="Kiểm thử với cấu hình riêng")
    args = parser.parse_args()
    main(args.area, test_mode=args.test)
