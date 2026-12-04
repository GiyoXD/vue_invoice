from typing import Iterable, List, Optional


class DataValidationError(Exception):
    """User-facing validation error for missing or inconsistent data.

    This exception is caught separately in the API layer to return
    a clean, human-readable error message without traceback noise.
    """

    def __init__(
        self,
        message: str,
        *,
        errors: Optional[List[str]] = None,
        bypassable_kinds: Optional[Iterable[str]] = None,
    ):
        super().__init__(message)
        self.errors: List[str] = list(errors) if errors is not None else [message]
        self.bypassable_kinds: frozenset[str] = frozenset(bypassable_kinds or ())

    @classmethod
    def combine(cls, validation_errors: List["DataValidationError"]) -> "DataValidationError":
        if len(validation_errors) == 1:
            return validation_errors[0]
        all_messages = [msg for err in validation_errors for msg in err.errors]
        all_kinds = frozenset().union(*(err.bypassable_kinds for err in validation_errors))
        return cls(
            "\n\n".join(str(err) for err in validation_errors),
            errors=all_messages,
            bypassable_kinds=all_kinds,
        )
