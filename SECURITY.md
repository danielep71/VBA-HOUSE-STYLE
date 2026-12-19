# 🔒 Security policy

## ✅ Supported versions

Only the latest release receives fixes. The checker and `--fix` run locally,
read and write the `.bas`, `.cls` and `.frm` files you give them, and use no
network.

## 📣 Reporting a vulnerability

Please do not open a public issue. Use GitHub's private reporting: on the
repository page, **Security** > **Report a vulnerability**. Describe what
happens, the smallest input that shows it, and the version (the tag or the
`version` in `.claude-plugin/plugin.json`).

This is a one-person project: replies are on a best-effort basis.

## 🎯 What counts

- `--fix` changing code, or writing outside the files it was given.
- The checker running code from a file it reads, or crashing on a damaged
  file.
- A release, workflow or plugin ZIP that ships something other than the
  tagged source.
