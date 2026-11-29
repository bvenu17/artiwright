# Security policy

## Supported versions

Security fixes go into the latest 0.x release. Upgrade to it to get them.

## Reporting a vulnerability

Report vulnerabilities privately through GitHub's private vulnerability reporting on this
repository: **Security → Report a vulnerability**. Don't open a public issue.

Include what you found, how to reproduce it (a file or code that triggers it helps), and what an
attacker could do with it. Artiwright is maintained by one person: I aim to reply within a week
and will keep you updated until it's fixed. You'll be credited in the release notes unless you'd
rather not be.

## What the sandbox is for

Agents build documents by writing code, and `artiwright_run` runs that code in a sandbox: a
separate Node.js process per session, started with Node's permission model, with file access
limited to the session folder, no child processes or worker threads, no native addons after
start-up, an empty environment, a time and memory limit, and network modules turned off.

The sandbox is there to contain **mistakes in code an AI writes**, and to make abuse harder. It is
not a security boundary you should rely on alone against someone deliberately attacking it:

- Node.js documents its permission model as a seat belt, not a guarantee against malicious code.
- Network blocking is done in JavaScript, by turning off Node's network modules; it isn't enforced
  by the operating system.
- The renderer is native code, loaded at start-up, and runs outside the permission model's reach.
- With `ARTIWRIGHT_SANDBOX=off` (Python: `sandbox=False`) agent code runs inside the server
  process with all of its access, and files are read and drawn there too. Use that only on your own machine with agents you trust.

What else to know:

- A local server (stdio, used by desktop apps) saves finished files with `artiwright_finalize`
  into your working folder or any path you name that your account can write; it never overwrites
  an existing file. Over HTTP, finished files stay in the session's outputs folder.
- Opened files (`artiwright_open`) are size-limited and checked for zip bombs, and engine calls
  time out. A file is read, laid out, drawn and checked (open, inspect, render, lint, apply,
  finalize) in its session's sandbox process too, so the fonts and pictures in it are parsed
  there, never in the server process.
- A file from elsewhere can link to outside resources (a picture on a network share loads when the
  file opens). They're kept as they were; `artiwright_finalize` lists each one as a warning.
- Artiwright itself makes no network requests and sends no telemetry. Your agent sends what it
  reads to its model provider, as with any tool.

### Recommended setup for untrusted input

When users you don't trust (or several tenants) send files or prompts, add operating-system
isolation around the server:

- Run the [container image](container/Dockerfile) as its non-root user, with no outbound network,
  a read-only root filesystem (a writable volume for sessions and a `tmpfs` for `/tmp`), all Linux
  capabilities dropped and `no-new-privileges`.
- Set a long random `ARTIWRIGHT_MCP_TOKEN` (required to listen beyond localhost) and serve it
  behind HTTPS.
- Keep the sandbox on, give each tenant its own sessions folder or server, and delete old
  sessions on a schedule.

## In scope

- Escaping the sandbox that runs agent code (`artiwright_run`): reading or writing outside the
  session folder, reaching the network, starting processes, loading native code.
- Path traversal or reading host files through any MCP tool or option.
- The HTTP server: authentication, cross-site requests, one session's data reaching another.
- Crashes, hangs or memory exhaustion from a malicious .pptx, .xlsx or embedded image.
