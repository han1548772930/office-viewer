//! Checked conversion from SQLite's signed integer representation.

use rusqlite::{Error, Row};
use rusqlite::types::Type;

pub(crate) fn unsigned(row: &Row<'_>, column: usize) -> rusqlite::Result<u64> {
    u64::try_from(row.get::<_, i64>(column)?).map_err(|error|
        Error::FromSqlConversionFailure(column, Type::Integer, Box::new(error)))
}

pub(crate) fn optional_unsigned(row: &Row<'_>, column: usize) -> rusqlite::Result<Option<u64>> {
    row.get::<_, Option<i64>>(column)?.map(|value|
        u64::try_from(value).map_err(|error|
            Error::FromSqlConversionFailure(column, Type::Integer, Box::new(error))))
        .transpose()
}

pub(crate) fn count(row: &Row<'_>, column: usize) -> rusqlite::Result<usize> {
    usize::try_from(row.get::<_, i64>(column)?).map_err(|error|
        Error::FromSqlConversionFailure(column, Type::Integer, Box::new(error)))
}
