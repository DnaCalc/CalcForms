//! DNA Calc's Series dialog, copied from `apps/dna-kit/src/dialogs/fill_series.rs`: that crate needs the page.

use crate::model::{Choice, Field, FieldId, Kind, Spec, State, Tab};

pub const AXIS: FieldId = "series.axis";
pub const TYPE: FieldId = "series.type";
pub const DATE_UNIT: FieldId = "series.date-unit";
pub const TREND: FieldId = "series.trend";
pub const STEP: FieldId = "series.step";
pub const STOP: FieldId = "series.stop";

pub fn state() -> State {
    let options = |list: &[(&str, &str)]| {
        Kind::Options(
            list.iter()
                .map(|(value, label)| Choice::new(*value, *label))
                .collect(),
        )
    };
    let spec = Spec {
        id: "fill-series",
        title: "Series",
        accept: "OK",
        tabs: vec![Tab {
            id: "series",
            label: "Series",
            fields: vec![
                Field::new(
                    AXIS,
                    "Series in",
                    options(&[("rows", "&Rows"), ("columns", "&Columns")]),
                ),
                Field::new(
                    TYPE,
                    "Type",
                    options(&[
                        ("linear", "&Linear"),
                        ("growth", "&Growth"),
                        ("date", "&Date"),
                        ("auto", "&AutoFill"),
                    ]),
                ),
                Field::new(
                    DATE_UNIT,
                    "Date unit",
                    options(&[
                        ("day", "Da&y"),
                        ("weekday", "&Weekday"),
                        ("month", "&Month"),
                        ("year", "Y&ear"),
                    ]),
                ),
                Field::new(TREND, "&Trend", Kind::Check),
                Field::new(STEP, "&Step value", Kind::Edit { max_length: 64 }),
                Field::new(STOP, "Sto&p value", Kind::Edit { max_length: 64 }),
            ],
        }],
    };
    let mut state = State::new(spec, []);
    state.set_choice(AXIS, "columns");
    state.set_choice(TYPE, "linear");
    state.set_choice(DATE_UNIT, "day");
    state.set_text(STEP, "1");
    state.settle();
    state
}

pub fn enabled(state: &State, field: FieldId) -> bool {
    let kind = state.choice(TYPE);
    let supports_trend = matches!(kind, Some("linear" | "growth"));
    match field {
        DATE_UNIT => kind == Some("date"),
        TREND => supports_trend,
        STEP => kind != Some("auto") && !(supports_trend && state.flag(TREND) == Some(true)),
        STOP => kind != Some("auto"),
        _ => true,
    }
}
