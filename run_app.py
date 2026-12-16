import sys

if __name__ == "__main__":
    from multiprocessing import freeze_support
    freeze_support()
    if len(sys.argv) > 1 and sys.argv[1] == "--cli":
        # Redirected Windows pipes may default to a non-Chinese ANSI code page.
        for stream in (sys.stdout, sys.stderr):
            if hasattr(stream, "reconfigure") and not stream.isatty():
                stream.reconfigure(encoding="utf-8")
        del sys.argv[1]
        from commentextract.cli import main
        raise SystemExit(main())
    from commentextract.app import main
    raise SystemExit(main())
