#!/usr/bin/env python3
"""CLI for add-property (dev / automation). Primary user path is the web UI."""
import argparse
import sys
from pathlib import Path

from wwr_app.config import resolve_path
from wwr_app.engine.property_setup import PropertySetupError, add_property_to_workpaper_and_mapping


def main():
    p = argparse.ArgumentParser(description='Add a new property to prior workpaper + mapping.')
    p.add_argument('--prior', required=True, help='Path to prior workpaper .xlsx')
    p.add_argument('--mapping', required=True, help='Path to Category Mapping .xlsx')
    p.add_argument('--pid', required=True, dest='property_id', help='4-digit property ID (leading zeros optional)')
    p.add_argument('--name', required=True, dest='property_name', help='Display name for mapping / workpaper label')
    p.add_argument('--workpaper-out', required=True, help='Output path for updated workpaper')
    p.add_argument('--mapping-out', required=True, help='Output path for updated mapping')
    args = p.parse_args()

    prior = resolve_path(args.prior)
    mapping = resolve_path(args.mapping)
    wo = resolve_path(args.workpaper_out)
    mo = resolve_path(args.mapping_out)

    try:
        result = add_property_to_workpaper_and_mapping(
            str(prior),
            str(mapping),
            args.property_id,
            args.property_name,
            str(wo),
            str(mo),
        )
    except PropertySetupError as e:
        print(f'Error: {e}', file=sys.stderr)
        sys.exit(1)

    print('Done.')
    for k, v in result.items():
        print(f'  {k}: {v}')


if __name__ == '__main__':
    main()
