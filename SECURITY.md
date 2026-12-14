# Security policy

## Reporting a problem

Please do not open a public issue for a security problem. Report it in private,
one of two ways:

- On GitHub, open the **Security** tab of this repository and press
  **Report a vulnerability**. Only you and the maintainers can read the report.
- By email, to [security@rutba.tech](mailto:security@rutba.tech).

We answer within fourteen days. There is no bounty programme.

## What to include

- The version of Rutba Office, which About shows, and whether it is the
  installed copy or the portable one.
- Your operating system and its version.
- The steps that show the problem, and what you expected to happen.
- A sample file, only if it holds nothing private.

## Which versions get fixes

Only the newest release. A fix ships in the next release, and older versions
are not patched. The installed copy on Windows offers each new release by
itself. The portable copy does not update, so take the newest one from the
[releases page](https://github.com/eharain/Rutba-Office/releases).

## Known limits

These are known today and need no report:

- The Windows builds are not code-signed, so SmartScreen warns on first run.
- Locker's encryption has not been audited by anyone outside the project.
- Talk messages are encrypted on the way to and from the Rutba service, but
  not end to end, so the service can read a message while it holds it. It
  holds each message until the other person's app has it, for 30 days at
  most. Calls are encrypted end to end.
