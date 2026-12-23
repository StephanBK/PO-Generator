"""The marks for suspected bugs and open decisions. Same idea as in the Estimating app."""
import pytest


class SuspectedBug(AssertionError):
    """Raised only by must(): the one check that a suspected bug is expected to break."""


def must(ok, message: str) -> None:
    if not ok:
        raise SuspectedBug(message)


def suspected_bug(number: str, text: str):
    """The test says what SHOULD happen. Reading the code says that today it does not.

    Result "xfailed"  = the bug is real.
    Result "FAILED"   = either the bug is not there (then remove this mark), or the test broke
                        before it reached must(). A broken test can never look like a proven bug.
    """
    return pytest.mark.xfail(raises=SuspectedBug, strict=True, reason=f"{number}: {text}")


# Not a bug and not approved behavior: the test pins what the app does today, and Stephan decides.
decision = pytest.mark.decision
