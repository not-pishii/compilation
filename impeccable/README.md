# impeccable

Vendored copy of the `impeccable` skill from
[pbakaus/impeccable](https://github.com/pbakaus/impeccable), pinned at
`b49177d32788f2dc585c42831d845dacf1ebed2c`.

Upstream is not a submodule here because the repository is about 900 MB: it
carries a full CLI application, Rust crates, an extension and a browser bundle.
The skill directory is 2.2 MB, most of it a font index and a browser script.
The layout matches upstream (`skills/impeccable`), so refreshing is a straight
copy.

Loaded through `skills.paths` as `~/projects/compilation/impeccable/skills/impeccable`.

## Refresh

```sh
git clone --filter=blob:none --sparse https://github.com/pbakaus/impeccable.git /tmp/impeccable
cd /tmp/impeccable
git sparse-checkout set .opencode/skills/impeccable
cp -r .opencode/skills/impeccable ~/projects/compilation/impeccable/skills/
```

Then update the commit in `SOURCES.json` and the table in
`~/.config/opencode/skills/ATTRIBUTION.md`.

## Runtime note

`SKILL.md` resolves its launcher from the skill base directory, which works with
any install path. Its hardcoded fallback `.opencode/skills/impeccable/scripts/impeccable`
only applies when the runtime reports no base directory, and does not match this
layout. On Windows without `sh`, use `scripts/impeccable.cmd`. The launcher
downloads its engine binary once on first run, so the first invocation needs
network access.

Licence: Apache-2.0.
