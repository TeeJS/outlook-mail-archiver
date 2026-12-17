"""Command-line interface.

    outlook-mail-archiver folders              list the Outlook folder tree
    outlook-mail-archiver export               run Stage 1 export
    outlook-mail-archiver import <package>     Stage 2: show/run the import
    outlook-mail-archiver reconcile <package>  reconcile import output vs manifest
    outlook-mail-archiver verify <package>     per-message check vs the archive
    outlook-mail-archiver pilot                export, then show the import command
    outlook-mail-archiver prune                delete OLD, already-archived mail
                                               (dry-run unless --apply)
    outlook-mail-archiver gmail-inventory      list Gmail labels + age spread
    outlook-mail-archiver gmail-prune          delete OLD, already-archived Gmail
                                               mail (dry-run unless --apply)

All source access is read-only. Exit status is non-zero when anything is left
failed or unresolved.
"""
from __future__ import annotations

import argparse
import sys
from pathlib import Path

from .config import ConfigError, load_config
from .import_driver import documented_command, parse_import_output
from .reconcile import ImportCounts, load_manifest, reconcile


def _load(args) -> "object":
    try:
        return load_config(args.config)
    except ConfigError as exc:
        print(f"config error: {exc}", file=sys.stderr)
        raise SystemExit(2)


def cmd_folders(args) -> int:
    from .outlook_com import OutlookError, list_folders, outlook_session
    from .paths import display_path

    config = _load(args)
    try:
        with outlook_session(config.outlook_store) as (_ns, store):
            print(f"# Store: {store.DisplayName}")
            for segments, folder in list_folders(store):
                try:
                    count = folder.Items.Count
                except Exception:
                    count = "?"
                print(f"{display_path(segments)}\t[{count}]")
    except OutlookError as exc:
        print(f"outlook error: {exc}", file=sys.stderr)
        return 2
    return 0


def cmd_export(args) -> int:
    from .export import run_export
    from .outlook_com import OutlookError, require_outlook_in_session

    config = _load(args)
    try:
        # Check Outlook is reachable before the archive is indexed, which can
        # take many minutes on an incremental run.
        require_outlook_in_session()
        summary = run_export(
            config,
            incremental=(True if getattr(args, "incremental", False) else None),
            full_sweep=getattr(args, "full", False),
        )
    except OutlookError as exc:
        print(f"outlook error: {exc}", file=sys.stderr)
        return 2
    except ValueError as exc:
        print(f"{exc}", file=sys.stderr)
        return 2

    print(f"Export package: {summary.package_dir}")
    print(f"  processed:             {summary.processed}")
    print(f"  exported:              {summary.exported}")
    print(f"  skipped (in archive):  {summary.skipped_already_archived}")
    print(f"  skipped (duplicate):   {summary.skipped_duplicate}")
    print(f"  skipped (unsupported): {summary.skipped_unsupported}")
    print(f"  message-id conflicts:  {summary.conflicts}")
    print(f"  degraded (incomplete): {summary.degraded}")
    print(f"  failed:                {summary.failed}")
    if summary.conflicts:
        print("  note: distinct messages share a Message-ID; both were exported,"
              " but the archive will keep one. See manifest 'conflicts'.")
    if summary.degraded:
        print("  note: some mail items lost content (dropped recipient, unresolved"
              " sender, or inline fallback); they are exported but flagged "
              "'degraded' and will not pass clean verification.")
    if summary.errors:
        print("  errors:")
        for e in summary.errors[:20]:
            print(f"    - {e}")
        if len(summary.errors) > 20:
            print(f"    ... and {len(summary.errors) - 20} more (see manifest.json)")
    if not summary.ok:
        print("Export completed WITH failures (see manifest.json).", file=sys.stderr)
        return 1
    if summary.degraded:
        print(f"Export completed, but {summary.degraded} mail item(s) are "
              "incomplete (degraded) and will not pass clean verification.")
        return 0
    print("Export completed cleanly.")
    return 0


def cmd_import(args) -> int:
    config = _load(args)
    pkg = Path(args.package)
    parts = sorted(pkg.glob("messages*.zip"))
    if not parts:
        print(f"no messages*.zip in {pkg}", file=sys.stderr)
        return 2

    print(f"Export package: {pkg}")
    print(f"ZIP part(s) to import ({len(parts)}):")
    for p in parts:
        print(f"  {p.name}   ({p.stat().st_size / 1024 / 1024:.1f} MB)")
    print()
    print("Web upload: Mail-Archiver -> Mail Accounts -> Import -> Import EML,")
    print("  target the IMPORT account, and upload EACH part above (order does not")
    print("  matter; duplicates are skipped by Message-ID).")
    if config.mail_archiver.import_command:
        print("\nOr via the configured CLI import, per part, e.g.:")
        for p in parts:
            print(f"    {documented_command(config, p)}")
    print(f"\nThen confirm:  outlook-mail-archiver verify {pkg}")
    return 0


def cmd_reconcile(args) -> int:
    _load(args)  # validates config exists
    pkg = Path(args.package)
    if args.import_output:
        text = Path(args.import_output).read_text(encoding="utf-8", errors="replace")
    else:
        print("Paste the Mail-Archiver import summary, then Ctrl-Z/Ctrl-D:",
              file=sys.stderr)
        text = sys.stdin.read()
    counts = parse_import_output(text)
    try:
        manifest = load_manifest(pkg)
    except FileNotFoundError as exc:
        print(f"reconcile: {exc}", file=sys.stderr)
        return 2
    result = reconcile(manifest, counts)
    _print_reconcile(result)
    return 0 if result.counts_consistent else 1


def cmd_verify(args) -> int:
    from .verify import ArchiveClient, verify

    config = _load(args)
    ma = config.mail_archiver
    if not ma.base_url or not ma.api_key or not ma.import_account_id:
        print("verify needs mail_archiver.base_url, api_key and import_account_id "
              "in config.toml.", file=sys.stderr)
        return 2
    try:
        manifest = load_manifest(Path(args.package))
    except FileNotFoundError as exc:
        print(f"verify: {exc}", file=sys.stderr)
        return 2
    client = ArchiveClient(ma.base_url, ma.api_key, ma.import_account_id,
                           db_connection=ma.db_connection,
                           log=lambda msg: print(f"  {msg}", flush=True))
    result = verify(manifest, client)
    print("Per-message verification against the archive:")
    print(f"  checked:               {result.checked}")
    print(f"  present (Message-ID):  {result.present}")
    print(f"  present (subject match): {result.present_fallback}")
    print(f"  confirmed total:       {result.confirmed}")
    print(f"  ambiguous (subject, no free copy): {len(result.ambiguous)}")
    print(f"  missing (not in archive): {len(result.missing)}")
    print(f"  unresolved conflicts:  {result.unresolved_conflicts}")
    print(f"  query errors:          {len(result.errors)}")
    print(f"  source failed:         {result.source_failed}")
    print(f"  source folder errors:  {result.source_errors}")
    print(f"  degraded mail:         {result.source_degraded}")
    print(f"  non-mail skipped:      {result.skipped_unsupported}")
    for e in result.errors[:10]:
        print(f"    - {e}")
    if result.present_fallback:
        print("  note: 'present (subject match)' are messages found by subject, "
              "not Message-ID — the archive re-derived their Message-ID on import "
              "(e.g. SendGrid/Marketo ids). They ARE in the archive.")
    if result.unresolved_conflicts:
        print("  note: unresolved conflicts are distinct source messages that "
              "share one Message-ID (often the same mail filed in multiple "
              "folders); the archive keeps one copy, so the duplicates cannot be "
              "individually confirmed.")
    if result.source_failed or result.source_errors or result.source_degraded:
        print("  note: the export was incomplete (failures, folder errors, or "
              "degraded mail); verification cannot report full success.")
    if result.skipped_unsupported:
        print("  note: non-mail items were skipped by design (see manifest); "
              "they are not part of the mail transfer.")
    # Advance the incremental high-water mark over everything confirmed present
    # (not only on a clean verified_success — conflicts/degraded/ambiguous items
    # are in the archive and must not stall unattended sync). Forward-only.
    _advance_watermark(config, manifest, result)
    if result.verified_success:
        tail = (f" {result.skipped_unsupported} non-mail item(s) were excluded "
                f"by design (not part of the mail transfer)."
                if result.skipped_unsupported else "")
        print("  => VERIFIED: every EXPORTED mail message is present in the "
              f"archive.{tail}")
        return 0
    print("  => NOT verified (see tiers above). Mail confirmed present in the "
          "archive is counted; the watermark advanced over it.", file=sys.stderr)
    return 1


def _advance_watermark(config, manifest, result) -> None:
    """Move the incremental high-water mark to the newest CONFIRMED-present
    message date. Strictly-missing messages are excluded so a genuine gap keeps
    its date in the re-export window; conflicts/degraded/ambiguous count as
    present. Forward-only (enforced by advance_high_water_mark)."""
    from .state import advance_high_water_mark
    from .verify import confirmed_max_date

    # Never advance on a run that could not reach the archive: query errors mean
    # the index is empty, so NOTHING was actually confirmed. Advancing here would
    # silently skip the whole mailbox on the next incremental run.
    if result.errors:
        print("  watermark NOT advanced: the archive could not be indexed "
              "(see query errors above).", file=sys.stderr)
        return

    newest = confirmed_max_date(manifest, result)
    if newest is not None and config.mail_archiver.import_account_id:
        advance_high_water_mark(config.export.staging_dir,
                                config.mail_archiver.import_account_id, newest)
        print(f"  watermark advanced to {newest.isoformat()}")


def cmd_prune(args) -> int:
    from .outlook_com import OutlookError
    from .prune import run_prune
    from .prune_config import PruneConfigError, load_prune_config
    from .verify import ArchiveError

    config = _load(args)
    ma = config.mail_archiver
    if not ma.base_url or not ma.api_key or not ma.import_account_id:
        print("prune needs mail_archiver.base_url, api_key and import_account_id "
              "in config.toml (same as verify).", file=sys.stderr)
        return 2
    try:
        rules = load_prune_config(args.rules)
    except PruneConfigError as exc:
        print(f"prune rules error: {exc}", file=sys.stderr)
        return 2

    # In --apply mode from a terminal, confirm the real count before deleting
    # anything. A scheduled (non-interactive) run proceeds without a prompt; pass
    # --yes to skip the prompt explicitly.
    def confirm(total: int) -> bool:
        if args.yes or not sys.stdin.isatty():
            return True
        try:
            ans = input(f"\nDelete {total} message(s) to Deleted Items? [y/N] ")
        except EOFError:
            return False
        return ans.strip().lower() in ("y", "yes")

    try:
        report = run_prune(config, rules, apply=args.apply, reindex=args.reindex,
                           confirm=confirm, log=print)
    except ArchiveError as exc:
        print(f"archive error: {exc}\n  Nothing was deleted — the archive could "
              f"not be indexed, so nothing could be confirmed.", file=sys.stderr)
        return 2
    except OutlookError as exc:
        print(f"outlook error: {exc}", file=sys.stderr)
        return 2

    _print_prune(report)
    if report.total_errors or any(not f.resolved for f in report.folders):
        return 1
    return 0


def _print_prune(report) -> None:
    from .prune import (DELETE, KEEP_NO_DATE, KEEP_NO_MSGID, KEEP_NOT_ARCHIVED,
                        KEEP_TOO_NEW)

    print("\nPrune report (delete = older than the folder's age AND confirmed in "
          "the archive):")
    for fr in report.folders:
        name = fr.path + (" (+subfolders)" if fr.recursive else "")
        if not fr.resolved:
            print(f"\n  {name}\n    ! folder not found — skipped")
            continue
        c = fr.counts
        verb = "deleted" if report.applied else "would delete"
        print(f"\n  {name}   (older than {fr.age_days}d, {fr.delete_mode})")
        print(f"    scanned:          {fr.scanned}")
        print(f"    {verb}:    {fr.deleted if report.applied else c[DELETE]:>8}")
        print(f"    keep, too new:    {c[KEEP_TOO_NEW]:>8}")
        print(f"    skip, not in archive: {c[KEEP_NOT_ARCHIVED]:>8}")
        if c[KEEP_NO_MSGID]:
            print(f"    skip, no Message-ID:  {c[KEEP_NO_MSGID]:>8}")
        if c[KEEP_NO_DATE]:
            print(f"    skip, no date:        {c[KEEP_NO_DATE]:>8}")
        if c["not_mail"]:
            print(f"    skip, not mail:       {c['not_mail']:>8}")
        for e in fr.errors[:5]:
            print(f"    - {e}")
        if len(fr.errors) > 5:
            print(f"    ... and {len(fr.errors) - 5} more errors")

    print(f"\n  archive index: {report.index_stats.get('total', '?')} Message-IDs "
          f"(+{report.index_stats.get('added', 0)} this run)")
    if report.applied:
        print(f"  => APPLIED: deleted {report.total_deleted} message(s) to "
              f"Deleted Items. {report.total_errors} error(s).")
    else:
        print(f"  => DRY RUN: nothing was deleted. {report.total_candidates} "
              f"message(s) would be deleted. Re-run with --apply to delete.")


def cmd_gmail_prune(args) -> int:
    from .gmail_prune import GmailError, run_gmail_prune
    from .gmail_prune_config import (GmailPruneConfigError,
                                     load_gmail_prune_config)
    from .verify import ArchiveError

    config = _load(args)
    ma = config.mail_archiver
    if not ma.base_url or not ma.api_key:
        print("gmail-prune needs mail_archiver.base_url and api_key in config.toml.",
              file=sys.stderr)
        return 2
    g = config.gmail
    if not g.email or not g.account_id:
        print("gmail-prune needs [gmail] email and account_id (the archive account "
              "id for this mailbox) in config.toml.", file=sys.stderr)
        return 2
    if not g.app_password:
        print("gmail-prune needs a Gmail app password: set gmail.app_password in "
              "config.toml, or the OMA_GMAIL_APP_PASSWORD environment variable.",
              file=sys.stderr)
        return 2
    try:
        rules = load_gmail_prune_config(args.rules)
    except GmailPruneConfigError as exc:
        print(f"gmail prune rules error: {exc}", file=sys.stderr)
        return 2

    def confirm(total: int) -> bool:
        if args.yes or not sys.stdin.isatty():
            return True
        try:
            ans = input(f"\nMove {total} message(s) to Gmail Trash "
                        f"(recoverable for 30 days)? [y/N] ")
        except EOFError:
            return False
        return ans.strip().lower() in ("y", "yes")

    try:
        report = run_gmail_prune(config, rules, apply=args.apply,
                                 reindex=args.reindex, confirm=confirm, log=print)
    except ArchiveError as exc:
        print(f"archive error: {exc}\n  Nothing was deleted — the archive could "
              f"not be indexed, so nothing could be confirmed.", file=sys.stderr)
        return 2
    except GmailError as exc:
        print(f"gmail error: {exc}", file=sys.stderr)
        return 2

    _print_gmail_prune(report)
    if report.total_errors or any(not l.resolved for l in report.labels):
        return 1
    return 0


def _print_gmail_prune(report) -> None:
    from .prune import KEEP_NO_DATE, KEEP_NO_MSGID, KEEP_NOT_ARCHIVED
    from .prune import DELETE

    print("\nGmail prune report (delete = older than the label's age AND confirmed "
          "in the archive):")
    for lr in report.labels:
        if not lr.resolved:
            print(f"\n  {lr.label}\n    ! label not found / not selectable — skipped")
            continue
        c = lr.counts
        verb = "moved to Trash" if report.applied else "would delete"
        print(f"\n  {lr.label}   (older than {lr.age_days}d, {lr.delete_mode})")
        print(f"    total in label:   {lr.total:>8}")
        print(f"    aged examined:    {lr.examined:>8}")
        print(f"    {verb}:  {lr.deleted if report.applied else c[DELETE]:>8}")
        print(f"    keep, too new:    {lr.too_new:>8}")
        print(f"    skip, not in archive: {c[KEEP_NOT_ARCHIVED]:>8}")
        if c[KEEP_NO_MSGID]:
            print(f"    skip, no Message-ID:  {c[KEEP_NO_MSGID]:>8}")
        if c[KEEP_NO_DATE]:
            print(f"    skip, no date:        {c[KEEP_NO_DATE]:>8}")
        for e in lr.errors[:5]:
            print(f"    - {e}")
        if len(lr.errors) > 5:
            print(f"    ... and {len(lr.errors) - 5} more errors")

    print(f"\n  archive index: {report.index_stats.get('total', '?')} Message-IDs "
          f"(+{report.index_stats.get('added', 0)} this run)")
    if report.applied:
        print(f"  => APPLIED: moved {report.total_deleted} message(s) to Gmail "
              f"Trash (recoverable for 30 days). {report.total_errors} error(s).")
    else:
        print(f"  => DRY RUN: nothing was deleted. {report.total_candidates} "
              f"message(s) would be moved to Trash. Re-run with --apply to delete.")


def cmd_gmail_inventory(args) -> int:
    from .gmail_prune import GmailError, connect, summarize_labels

    config = _load(args)
    g = config.gmail
    if not g.email:
        print("gmail-inventory needs [gmail] email in config.toml.", file=sys.stderr)
        return 2
    if not g.app_password:
        print("gmail-inventory needs a Gmail app password: set gmail.app_password "
              "in config.toml, or the OMA_GMAIL_APP_PASSWORD environment variable.",
              file=sys.stderr)
        return 2
    try:
        mbox = connect(g)
    except GmailError as exc:
        print(f"gmail error: {exc}", file=sys.stderr)
        return 2
    ages = (30, 90, 180, 365, 730)
    try:
        rows = summarize_labels(mbox, ages=ages, log=print)
    finally:
        mbox.logout()

    print("\nGmail label inventory (counts = messages older than N days, by server "
          "receive date):")
    header = f"  {'label':<34}{'total':>9}" + "".join(f"{'>' + str(a) + 'd':>9}" for a in ages)
    print(header)
    print("  " + "-" * (len(header) - 2))
    for r in rows:
        label = (r["label"][:33] + "…") if len(r["label"]) > 34 else r["label"]
        if r.get("error"):
            print(f"  {label:<34}{'ERR':>9}   {r['error']}")
            continue
        line = f"  {label:<34}{r['total']:>9}"
        for a in ages:
            v = r["older_than"].get(a)
            line += f"{(v if v is not None else '?'):>9}"
        print(line)
    print("\nPick labels and cutoffs from this, then fill in gmail-prune-rules.yaml "
          "and run:  outlook-mail-archiver gmail-prune   (dry run; add --apply to delete)")
    return 0


def cmd_pilot(args) -> int:
    rc = cmd_export(args)
    if rc not in (0, 1):
        return rc
    # Show the import command for the newest package.
    config = _load(args)
    packages = sorted(config.export.staging_dir.glob("export-*"))
    if packages:
        print("\nNext — import this package:")
        print(f"    outlook-mail-archiver import {packages[-1]}")
    return rc


def _print_reconcile(result) -> None:
    print("Reconciliation (exported = imported + duplicates + failed):")
    print(f"  exported:       {result.exported}")
    print(f"  imported:       {result.imported}")
    print(f"  duplicates:     {result.duplicates}")
    print(f"  failed (import):{result.failed}")
    print(f"  failed (export):{result.export_failed}")
    print(f"  unresolved:     {result.unresolved}")
    if result.counts_consistent:
        print("  => counts consistent (necessary, NOT sufficient). Run "
              "`verify` for per-message archive confirmation before trusting it.")
    elif result.exported == 0:
        print("  => nothing was exported; not a success. Check the export.")
    elif not result.balanced:
        print("  => UNRESOLVED messages: counts do not balance. Do not treat as done.")
    else:
        print("  => balanced, but there were failures (import and/or export); "
              "see the reports.")


def build_parser() -> argparse.ArgumentParser:
    # A shared parent so --config is accepted both before and after the command
    # (outlook-mail-archiver --config x export  AND  ... export --config x).
    common = argparse.ArgumentParser(add_help=False)
    common.add_argument("--config", default="config.toml", help="path to config.toml")

    p = argparse.ArgumentParser(prog="outlook-mail-archiver", description=__doc__,
                                parents=[common])
    sub = p.add_subparsers(dest="command", required=True)

    sub.add_parser("folders", parents=[common],
                   help="list the Outlook folder tree").set_defaults(func=cmd_folders)
    pe = sub.add_parser("export", parents=[common], help="run the export stage")
    pe.add_argument("--incremental", action="store_true",
                    help="skip messages already in the archive (incremental sync)")
    pe.add_argument("--full", action="store_true",
                    help="full sweep: ignore the incremental date window")
    pe.set_defaults(func=cmd_export)

    pi = sub.add_parser("import", parents=[common],
                        help="show or run the import for a package")
    pi.add_argument("package", help="export package directory")
    pi.set_defaults(func=cmd_import)

    pr = sub.add_parser("reconcile", parents=[common],
                        help="reconcile import output vs manifest")
    pr.add_argument("package", help="export package directory")
    pr.add_argument("--import-output", help="file with the importer's summary output")
    pr.set_defaults(func=cmd_reconcile)

    pv = sub.add_parser("verify", parents=[common],
                        help="per-message check that exports reached the archive")
    pv.add_argument("package", help="export package directory")
    pv.set_defaults(func=cmd_verify)

    pp = sub.add_parser("pilot", parents=[common],
                        help="export then show the import command")
    pp.set_defaults(func=cmd_pilot)

    pn = sub.add_parser("prune", parents=[common],
                        help="delete old, already-archived mail (dry-run by default)")
    pn.add_argument("--rules", default="prune-rules.yaml",
                    help="path to prune-rules.yaml")
    pn.add_argument("--apply", action="store_true",
                    help="actually delete (default is a dry run that deletes nothing)")
    pn.add_argument("--reindex", action="store_true",
                    help="rebuild the archive Message-ID index from scratch")
    pn.add_argument("--yes", action="store_true",
                    help="skip the interactive confirm in --apply mode")
    pn.set_defaults(func=cmd_prune)

    pgi = sub.add_parser("gmail-inventory", parents=[common],
                         help="list Gmail labels with counts and age spread (read-only)")
    pgi.set_defaults(func=cmd_gmail_inventory)

    pg = sub.add_parser("gmail-prune", parents=[common],
                        help="delete old, already-archived Gmail mail (dry-run by default)")
    pg.add_argument("--rules", default="gmail-prune-rules.yaml",
                    help="path to gmail-prune-rules.yaml")
    pg.add_argument("--apply", action="store_true",
                    help="actually delete (default is a dry run that deletes nothing)")
    pg.add_argument("--reindex", action="store_true",
                    help="rebuild the archive Message-ID index from scratch")
    pg.add_argument("--yes", action="store_true",
                    help="skip the interactive confirm in --apply mode")
    pg.set_defaults(func=cmd_gmail_prune)
    return p


def main(argv: list[str] | None = None) -> int:
    parser = build_parser()
    args = parser.parse_args(argv)
    return args.func(args)


if __name__ == "__main__":
    sys.exit(main())
