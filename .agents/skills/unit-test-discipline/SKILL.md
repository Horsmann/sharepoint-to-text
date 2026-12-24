---
name: unit-test-discipline
description: Enforce precise, deterministic Python unit tests using unittest.TestCase assertions, exact string comparisons, comprehensive state coverage, and explicit boundary testing.
---

# Unit Test Discipline

## Philosophy

A test must prove correctness, not suggest correctness.

Test the complete expected behavior of a unit.
Never weaken assertions for convenience.

Tests are executable specifications of the intended behavior.

## Testing Framework

Prefer Python's standard `unittest.TestCase` assertion methods
through a TestCase instance in standalone test functions.

    from unittest import TestCase

    tc = TestCase()

    def test_format_name():
        result = format_name("John", "Doe")

        tc.assertEqual("John Doe", result)

Reuse the existing test runner and project conventions.
Do not introduce additional testing dependencies without necessity.

## Exact Assertions

Always prefer precise, deterministic assertions.

Use:

- tc.assertEqual()
- tc.assertTrue()
- tc.assertFalse()
- tc.assertIsNone()
- tc.assertIsNotNone()
- tc.assertIs()
- tc.assertRaises()

Assert the complete expected value whenever possible.

Prefer:

    tc.assertEqual("Hello, John!", result)

Over:

    tc.assertIn("John", result)

The use of `assertIn` for text fields is strictly forbidden
unless explicitly authorized by the user.

Do not bypass this restriction using:

- Substring comparisons.
- String containment operators.
- Partial regular expression matches.
- startswith() or endswith().
- Other partial-match assertions.

If exact matching is genuinely unsuitable, explain why
and obtain explicit user confirmation before introducing
a partial text assertion.

## Exact String Matching

Compare the complete expected string, including:

- Capitalization.
- Punctuation.
- Whitespace.
- Line breaks.
- Ordering.
- Formatting.

Do not normalize, strip, or otherwise transform the actual
result merely to make a test pass.

When text is part of the defined behavior, test its exact
representation.

Define expected values explicitly.

Never derive the expected result using the same production
logic that is being tested.

## Comprehensive State Coverage

Test all meaningful states, not just the happy path.

For each tested behavior, identify:

- Valid inputs.
- Invalid inputs.
- Empty inputs.
- None values.
- Boundary values.
- Alternative states.
- Expected failures.

Each meaningful state must have an explicit expected outcome.

Do not assume untested states behave correctly.

## Domain and Boundary Coverage

When a domain contains a finite set of meaningful values,
test every value or distinct behavioral category.

For example, if values 1 through 3 are valid and values
4 through 5 are invalid, test all five values.

    def test_valid_states():
        for value in (1, 2, 3):
            with tc.subTest(value=value):
                tc.assertTrue(is_valid(value))

    def test_invalid_states():
        for value in (4, 5):
            with tc.subTest(value=value):
                tc.assertFalse(is_valid(value))

Also test values outside the defined domain where relevant.

If values 4 and 5 represent alternative valid states,
test their specific expected behavior instead of assuming
they are invalid.

For continuous or large domains, test meaningful equivalence
classes and their boundaries:

- Immediately below the lower boundary.
- The lower boundary.
- Representative internal values.
- The upper boundary.
- Immediately above the upper boundary.

Never leave a distinct behavioral category untested.

## Empty and Missing Values

Explicitly distinguish between:

- None.
- Empty strings.
- Whitespace-only strings.
- Empty collections.
- Zero.
- False.
- Missing fields.

These values are not automatically equivalent.

Test each applicable state according to its defined behavior.

Do not introduce support for invalid inputs merely to
make a test pass.

## Exception Testing

Assert the specific expected exception type.

    def test_invalid_value():
        with tc.assertRaises(ValueError) as context:
            parse_value("invalid")

        tc.assertEqual(
            "Invalid value",
            str(context.exception),
        )

Assert exact exception messages when those messages
are controlled by the application and part of its contract.

Never accept an arbitrary exception as proof of
correct error handling.

## Test Structure

Follow Arrange, Act, Assert.

- Arrange only the necessary input and dependencies.
- Act by executing the behavior under test.
- Assert the precise expected outcome.

Write each test so a reader can follow the scenario and its expected
results from top to bottom in one function.

When checking one structured result, write direct assertions in the
order the data appears. Give each object a descriptive local name,
group its assertions together, and separate groups with blank lines.
For nested data, check the collection size and then each child in order.

Keep these assertions inline even when the test gets long. Do not
move them into helper functions or compress them into a loop over
expected values just to shorten the test.

Use intention-revealing test names.

Each test must verify one coherent behavior.
Do not combine unrelated scenarios into a single test.

Use subTest for independent inputs sharing the same behavior.

Avoid unnecessary test helpers, fixtures, and abstractions.

## Mocking Discipline

- Test real behavior whenever possible.
- Mock external boundaries, not internal implementation details.
- Do not mock the unit being tested.
- Do not introduce mocks for simple deterministic objects.
- Verify interactions only when those interactions are
  part of the required behavior.
- Do not couple tests unnecessarily to implementation details.

## Determinism

Tests must produce consistent results regardless of:

- Execution order.
- System time.
- Randomness.
- Network availability.
- Local environment.
- Other tests.

Control nondeterministic dependencies explicitly.

Do not use arbitrary sleep statements.
Do not depend on live external services in unit tests.

## Regression Testing

When fixing a defect:

1. Write a test reproducing the defect.
2. Verify that the test fails for the expected reason.
3. Implement the smallest correct fix.
4. Verify that the test passes.
5. Verify that existing tests continue to pass.

Never weaken, delete, or bypass a valid failing test
to accommodate an incorrect implementation.

## Final Quality Gate

Before completing the task, verify:

- Can a reader verify each part of a structured result from top to
  bottom without opening a helper or tracing an assertion loop?
- Are complete expected values asserted?
- Are string assertions exact?
- Are partial text assertions absent?
- Are valid and invalid states covered?
- Are None and empty inputs covered where applicable?
- Are all distinct behavioral categories tested?
- Are boundary conditions covered?
- Are exception types correctly asserted?
- Are tests deterministic and independent?
- Is unnecessary mocking absent?
- Do all relevant tests pass?

Do not claim comprehensive coverage when meaningful
behavioral states remain untested.

## Prime Directive

Test what must happen.
Test what must not happen.
Test what happens when nothing is provided.
Test what happens when something invalid is provided.

Assert exactly. Cover every meaningful state.

Never mistake a passing test for proof of correctness
when the assertion itself is insufficient.
