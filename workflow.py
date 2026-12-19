"""Report review binding for the local workbook workflow."""
from dataclasses import dataclass
from hashlib import sha256


@dataclass(frozen=True)
class ReviewState:
    valid_records: int
    errors: int
    reminders: int
    order_error: bool = False

    @property
    def can_release(self) -> bool:
        return self.valid_records > 0 and self.errors == 0 and not self.order_error

    @property
    def reasons(self) -> tuple[str, ...]:
        reasons = []
        if self.errors:
            reasons.append(f"{self.errors} 条错误待修正")
        if not self.valid_records:
            reasons.append("没有有效成绩记录")
        if self.order_error:
            reasons.append("批次顺序无效")
        return tuple(reasons)


def workbook_digest(blob: bytes) -> str:
    return sha256(blob).hexdigest()


def review_token(source: str, filename: str, digest: str, thresholds, batch_order) -> tuple:
    """A review never carries over to a changed file, policy, source, or order."""
    return source, filename, digest, tuple(thresholds), tuple(batch_order)
