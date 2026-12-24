
---
name: logging-discipline
description: Enforce concise, structured, traceable logging using dictionary-based context passed through extra=, with disciplined log levels and bounded payloads.
---

# Logging Discipline

## Philosophy

Log meaning, not volume.

Every log entry must provide operational or diagnostic value.
Logging must explain what happened without introducing
unnecessary noise, overhead, or complexity.

## Structured Logging

Always use structured logging.

When using Python logging, pass dynamic contextual information
as a dictionary through the `extra=` parameter.

Correct:

    logger.info(
        "Document processed",
        extra={
            "document_id": document.id,
            "character_count": len(document.text),
            "duration_ms": duration_ms,
        },
    )

Incorrect:

    logger.info(f"Processed document {document.id}")

    logger.info("Processed document %s", document.id)

    logger.info({"document_id": document.id})

    logger.info(f"Document content: {document.text}")

## Mandatory Conventions

- Use static, concise, human-readable log messages.
- Pass all dynamic contextual values through `extra=`.
- Use consistent snake_case dictionary keys.
- Use explicit, intention-revealing field names.
- Preserve native value types such as numbers and booleans.
- Prefer flat dictionaries containing primitive values.
- Include units in field names where applicable.
- Avoid reserved Python LogRecord attribute names.
- Never manually serialize structured context into JSON strings.
- Never concatenate dynamic values into log messages.
- Never use f-strings for log messages.
- Never duplicate information between the message and context.

Use the existing logging framework and structured formatter.
Do not implement custom logging wrappers or serialization
infrastructure without a concrete requirement.

## Log Levels

### TRACE

Use only when supported by the existing logging framework
and necessary for fine-grained diagnostics.

### DEBUG

Use for internal information relevant to investigating behavior.

- Execution decisions.
- Selected strategies.
- Intermediate processing results.
- Input and output metadata.
- Cache hits and misses.
- External service interaction details.

DEBUG is not permission to dump raw payloads.

### INFO

Use for meaningful operational events.

- Application startup and shutdown.
- Significant state transitions.
- Completed business operations.
- Background job outcomes.
- Processing summaries.

INFO must communicate the operational story without exposing
unnecessary implementation details.

### WARN

Use for unexpected but recoverable conditions.

- Degraded functionality.
- Unexpected external responses.
- Approaching resource limits.
- Recoverable operational failures.

Do not warn about normal or expected behavior.

### ERROR

Use for failures that prevent successful completion
of an operation or require investigation.

Log failures once at the responsible handling boundary.

## Payload Discipline

Never log unrestricted payloads, regardless of log level.

Do not log:

- Entire request or response bodies.
- Long documents or generated texts.
- Complete serialized objects.
- Large collections.
- Binary or base64 content.
- Entire AI prompts or model responses.
- Full database records.

Instead, log meaningful metadata:

    logger.debug(
        "Document received",
        extra={
            "document_id": document.id,
            "content_type": document.content_type,
            "character_count": len(document.text),
        },
    )

Prefer identifiers, counts, lengths, types, durations,
statuses, and relevant allowlisted attributes.

When a text preview is genuinely necessary, limit it
to 200 characters and indicate whether it was truncated.

Never preview sensitive content.

Keep all logged values bounded.

## Traceability

Make related log entries correlatable.

Reuse existing contextual identifiers where available:

- correlation_id
- trace_id
- request_id
- job_id
- resource_id

Propagate relevant context across asynchronous operations
and service boundaries using existing mechanisms.

Do not duplicate identifiers already supplied by
the logging context.

Log meaningful operation boundaries and decisions,
not every function invocation.

## Exception Handling

Use the logging framework's native exception support.

    logger.exception(
        "Document processing failed",
        extra={
            "document_id": document.id,
            "processing_stage": stage,
        },
    )

- Preserve the original exception and stack trace.
- Use `logger.exception()` within exception handlers.
- Log an exception once at the responsible boundary.
- Never repeatedly log and rethrow the same exception.
- Do not silently swallow exceptions.
- Do not manually embed stack traces in log messages.
- Treat external exception messages as potentially sensitive.

## Security and Privacy

Never log sensitive information.

- Passwords.
- Tokens.
- API keys.
- Authorization headers.
- Session secrets.
- Sensitive personal information.
- Confidential business content.

Use explicitly allowlisted dictionary fields.

Never log an entire object and rely on subsequent redaction.

Apply these restrictions at every log level.

## Performance

- Avoid expensive computations solely for logging.
- Guard expensive DEBUG context construction when necessary.
- Do not serialize large objects.
- Avoid repetitive logging inside loops.
- Aggregate high-volume events into meaningful summaries.
- Reuse existing logging infrastructure.
- Do not introduce unnecessary logging dependencies.

## Final Quality Gate

Before adding or modifying logging, verify:

- Does this entry provide meaningful information?
- Is the log level appropriate?
- Is the message static and concise?
- Are dynamic values passed through `extra=`?
- Are field names consistent?
- Are payload sizes bounded?
- Can related events be correlated?
- Is sensitive information excluded?
- Is the event already logged elsewhere?

Remove any log entry that provides no operational
or diagnostic value.

## Prime Directive

Static messages. Structured context. Bounded payloads.

INFO tells the operational story.
DEBUG explains internal decisions.
WARN identifies degradation.
ERROR identifies failure.

Log enough to understand the system.
Never log more than necessary.
