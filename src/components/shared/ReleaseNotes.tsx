/**
 * A release's notes, which are that version's section of the changelog.
 *
 * They arrive grouped under `### Added`, `### Improved` and `### Fixed`, and
 * those markers are not something to put in front of anyone as punctuation: a
 * group name gets a line of its own and the rest is shown as it was written.
 * Nothing else is markup — the notes are prose and bullets. When several
 * releases are being skipped, each section is introduced by `## <version>`.
 */
export function ReleaseNotes({ text }: { text: string }) {
  return (
    <div className="max-h-40 space-y-0.5 overflow-auto rounded border border-border bg-muted/40 p-2 text-[11px] text-muted-foreground">
      {text.split("\n").map((line, index) => {
        const version = /^##\s+(.+)$/.exec(line);
        if (version) {
          return (
            <p key={index} className="pt-2 text-xs font-semibold text-foreground first:pt-0">
              {version[1]}
            </p>
          );
        }
        const group = /^###\s+(.+)$/.exec(line);
        if (group) {
          return (
            <p key={index} className="pt-1 font-medium text-foreground">
              {group[1]}
            </p>
          );
        }
        return (
          <p key={index} className="whitespace-pre-wrap">
            {line}
          </p>
        );
      })}
    </div>
  );
}
