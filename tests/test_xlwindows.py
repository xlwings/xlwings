import sys
from decimal import Decimal

import pytest

from xlwings import conversion

pytestmark = pytest.mark.skipif(sys.platform != "win32", reason="Windows backend only")


@pytest.mark.parametrize("value", [Decimal("0.038991"), [[1, Decimal("0.038991")]]])
def test_write_rejects_decimal(value):
    with pytest.raises(TypeError, match="Decimal.*currency"):
        conversion.write(value, None, {})


def test_write_explicit_decimal_conversions():
    value = Decimal("0.038991")
    assert conversion.write([float(value), str(value)], None, {}) == [
        [0.038991, "0.038991"]
    ]


def test_write_preserves_decimal_subclass():
    class CustomDecimal(Decimal):
        pass

    value = CustomDecimal("0.038991")
    assert conversion.write(value, None, {})[0][0] is value
