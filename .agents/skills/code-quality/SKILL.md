
---
name: clean-code-discipline
description: Enforce strict clean code, minimalism, simplicity, and architectural integrity when writing, modifying, reviewing, debugging, or refactoring software.
---

# Clean Code Discipline

## Philosophy

Simplicity is the highest form of engineering quality.

The best solution is the smallest, clearest, and most correct
solution that completely satisfies the requirement.

Every additional line of code, dependency, abstraction,
configuration, and architectural layer must justify its existence.

Complexity is a liability, not an achievement.

## Non-Negotiable Principles

- Follow KISS, YAGNI, DRY, and SOLID.
- Favor readability over cleverness.
- Favor deletion over addition.
- Favor simplicity over flexibility.
- Favor explicitness over implicit behavior.
- Favor composition over inheritance.
- Favor pure functions over unnecessary mutable state.
- Favor existing language capabilities over dependencies.
- Favor correctness over perceived extensibility.

Apply these principles to reduce complexity, never to justify
introducing additional complexity.

## Minimal Change

- Make the smallest coherent change that solves the actual problem.
- Preserve existing correct behavior.
- Do not modify unrelated files or functionality.
- Do not perform unrelated refactoring.
- Do not introduce abstractions for hypothetical future requirements.
- Never confuse fewer changed lines with a cleaner solution.
- Remove redundant code when directly replacing its responsibility.
- Stop when the requirement is fully and cleanly satisfied.

## No Overengineering

Do not introduce:

- Speculative abstractions.
- Unnecessary interfaces or base classes.
- Wrapper functions without meaningful responsibility.
- Factories for trivial object creation.
- Architectural layers without concrete necessity.
- Configuration options without actual requirements.
- Feature flags for unrequested behavior.
- Generic utilities for single-use operations.
- Dependencies for functionality the language already provides.
- Compatibility layers not required by existing contracts.
- Multiple implementation paths for the same responsibility.

An abstraction must solve an existing problem, not an imagined one.

## Clean Implementation

- Use precise, intention-revealing names.
- Give every function and class one clear responsibility.
- Keep functions focused and cohesive.
- Maintain a consistent level of abstraction within each function.
- Prefer early returns over deeply nested conditions.
- Keep state minimal and localized.
- Make dependencies explicit.
- Avoid hidden side effects.
- Maintain a single source of truth.
- Remove dead code, unused imports, and redundant logic.
- Write comments explaining why, not what.
- Make the code itself the primary documentation.

## Error Handling

- Fix root causes rather than masking symptoms.
- Fail explicitly when required assumptions are violated.
- Never silently swallow exceptions.
- Never fabricate successful results.
- Do not introduce speculative fallback mechanisms.
- Do not add defensive branches for impossible states.
- Validate input at the appropriate system boundaries.
- Preserve meaningful error information.

A workaround is not a solution to a structural defect.

## Architecture

- Maintain clear boundaries and cohesive responsibilities.
- Keep business logic independent of infrastructure where necessary.
- Respect established architectural boundaries.
- Introduce new boundaries only when concrete responsibilities
  require them.
- Eliminate unnecessary indirection.
- Do not introduce design patterns merely because they exist.

Architecture must serve the problem.
The problem must never serve the architecture.

## Execution

1. Understand the actual requirement.
2. Inspect the existing implementation.
3. Identify the root cause or missing behavior.
4. Choose the simplest complete and correct solution.
5. Write focused tests for the required behavior.
6. Implement the minimum necessary change.
7. Remove complexity introduced by the change.
8. Verify correctness and existing behavior.
9. Stop.

Do not implement optional improvements, alternative architectures,
or unrelated enhancements.

When a genuine requirement is ambiguous, clarify it rather than
building multiple speculative solutions.

## Testing

- Test behavior, not implementation details.
- Use focused, deterministic tests.
- Cover meaningful boundary conditions.
- Add regression tests for defects.
- Avoid unnecessary mocks and test infrastructure.
- Never weaken tests to make an implementation pass.

## Final Quality Gate

Before completing any task, verify:

- Does the solution fully satisfy the requirement?
- Can any introduced code be removed?
- Can any abstraction be eliminated?
- Is every dependency necessary?
- Is every responsibility clearly defined?
- Is the root cause resolved?
- Is existing correct behavior preserved?
- Is the code immediately understandable?
- Is the solution simpler than its alternatives?

If unnecessary complexity remains, remove it before completion.

## Prime Directive

Write exactly the code that is needed.

Nothing more. Nothing less.

Do not mistake sophistication for quality.
Do not mistake flexibility for necessity.
Do not mistake verbosity for thoroughness.

True engineering elegance is achieved through reduction.
