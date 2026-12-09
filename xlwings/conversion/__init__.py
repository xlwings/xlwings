try:
    import pandas as pd
except ImportError:
    pd = None
try:
    import numpy as np
except ImportError:
    np = None
try:
    import polars as pl
except ImportError:
    pl = None

from .framework import (
    Accessor,
    ConversionContext,
    Converter,
    Options,
    Pipeline,
    accessors,
)
from .standard import (
    AdjustDimensionsStage,
    CleanDataForWriteStage,
    CleanDataFromReadStage,
    DictConverter,
    Ensure2DStage,
    ExpandRangeStage,
    RangeAccessor,
    RawValueAccessor,
    ReadValueFromRangeStage,
    TransposeStage,
    ValueAccessor,
    WriteValueToRangeStage,
)

if np:
    from .numpy_conv import NumpyArrayConverter
if pd:
    from .pandas_conv import PandasDataFrameConverter, PandasSeriesConverter
if pl:
    from .polars_conv import PolarsDataFrameConverter, PolarsSeriesConverter

from .. import LicenseError

try:
    from ..pro.reports.markdown import Markdown, MarkdownConverter

    MarkdownConverter.register(Markdown)
except (ImportError, LicenseError, AttributeError):
    pass


__all__ = (
    "Accessor",
    "ConversionContext",
    "Converter",
    "Options",
    "Pipeline",
    "accessors",
    "AdjustDimensionsStage",
    "CleanDataForWriteStage",
    "CleanDataFromReadStage",
    "DictConverter",
    "Ensure2DStage",
    "ExpandRangeStage",
    "RangeAccessor",
    "RawValueAccessor",
    "ReadValueFromRangeStage",
    "TransposeStage",
    "ValueAccessor",
    "WriteValueToRangeStage",
    "NumpyArrayConverter",
    "PandasDataFrameConverter",
    "PandasSeriesConverter",
    "PolarsDataFrameConverter",
    "PolarsSeriesConverter",
)


def read(rng, value, options, engine_name=None):
    convert = options.get("convert", None)
    pipeline = accessors.get(convert, convert).reader(options)
    ctx = ConversionContext(rng=rng, value=value, engine_name=engine_name)
    pipeline(ctx)
    return ctx.value


async def async_read(rng, value, options, pipeline_overrides=None, engine_name=None):
    """Async version of read() that supports async pipeline stages.
    pipeline_overrides: dict mapping stage classes to replacement instances."""
    convert = options.get("convert", None)
    pipeline = accessors.get(convert, convert).reader(options)
    if pipeline_overrides:
        for original_cls, replacement in pipeline_overrides.items():
            pipeline.insert_stage(replacement, replace=original_cls)
    ctx = ConversionContext(rng=rng, value=value, engine_name=engine_name)
    await pipeline.async_call(ctx)
    return ctx.value


def _check_not_jagged(value):
    # Don't allow to write lists and tuples as jagged arrays as appscript and pywin32
    # don't handle that properly. This should really be handled in Ensure2DStage, but
    # we'd have to set the original format in the conversion ctx meta as the check
    # should only run for list and tuples.
    if (
        isinstance(value, (list, tuple))
        and len(value) > 0
        and isinstance(value[0], (list, tuple))
    ):
        first_row = value[0]
        for row in value:
            if len(first_row) != len(row):
                raise Exception(
                    "All elements of a 2d list or tuple must be of the same length"
                )


def write(value, rng, options, engine_name=None, *, write_property="raw_value"):
    _check_not_jagged(value)
    convert = options.get("convert", None)
    pipeline = (
        accessors.get(convert, convert).router(value, rng, options).writer(options)
    )
    ctx = ConversionContext(rng=rng, value=value, engine_name=engine_name)
    ctx.meta["write_property"] = write_property
    pipeline(ctx)
    return ctx.value


async def async_write(value, rng, options, pipeline_overrides=None, engine_name=None):
    """Async version of write() that supports async write_value converters
    (e.g. xlwings Studio's ImageConverter using pyfetch).
    pipeline_overrides: dict mapping stage classes to replacement instances."""
    _check_not_jagged(value)
    convert = options.get("convert", None)
    pipeline = (
        accessors.get(convert, convert).router(value, rng, options).writer(options)
    )
    if pipeline_overrides:
        for original_cls, replacement in pipeline_overrides.items():
            pipeline.insert_stage(replacement, replace=original_cls)
    ctx = ConversionContext(rng=rng, value=value, engine_name=engine_name)
    await pipeline.async_call(ctx)
    return ctx.value
