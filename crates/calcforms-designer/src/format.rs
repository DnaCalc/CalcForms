use super::*;

#[derive(Clone)]
struct Box2 {
    name: String,
    start: [f64; 2],
    size: [f64; 2],
}
impl Box2 {
    fn end(&self, a: usize) -> f64 {
        self.start[a] + self.size[a]
    }
}

pub(super) fn format_controls(file: &mut FormFile, cmd: &Value) -> Result<()> {
    let action = required(cmd, "action")?;
    let names = cmd["names"].as_array().ok_or("select controls first")?;
    let mut items = vec![];
    let mut boundary = None;
    let mut size = [0., 0.];
    let mut seen = BTreeSet::new();
    for v in names {
        let name = v.as_str().ok_or("expected control name")?;
        if !seen.insert(name.to_lowercase()) {
            return Err("duplicate selection".into());
        }
        let (f, i) = find(&mut file.root, name).ok_or("select controls first")?;
        if boundary
            .replace(f.storage_name.clone())
            .is_some_and(|s| s != f.storage_name)
        {
            return Err("select controls in one container".into());
        }
        let (w, h) = f.form.record.size(10)?;
        size = [w, h];
        let n = &f.children[i];
        let (x, y) = n.position();
        let (w, h) = n.size()?;
        items.push(Box2 {
            name: name.into(),
            start: [x, y],
            size: [w, h],
        });
    }
    let reference = items.last().ok_or("select a control")?.clone();
    let spacing = cmd["grid"].as_array();
    let mut grid = [6.; 2];
    for (a, g) in grid.iter_mut().enumerate() {
        if let Some(x) = spacing.and_then(|s| s.get(a)).and_then(Value::as_f64) {
            *g = x
        }
        if !(2.0..=60.).contains(g) {
            return Err("grid must be from 2 to 60 points".into());
        }
    }
    let a = usize::from(
        matches!(
            action,
            "tops" | "middles" | "bottoms" | "height" | "center_y" | "arrange_right"
        ) || action.starts_with("vertical_"),
    );
    let g = grid[a];
    match action {
        "lefts" | "centers" | "rights" | "tops" | "middles" | "bottoms" => {
            let factor = match action {
                "lefts" | "tops" => 0.,
                "rights" | "bottoms" => 1.,
                _ => 0.5,
            };
            for r in &mut items {
                r.start[a] = reference.start[a] + factor * (reference.size[a] - r.size[a]);
            }
        }
        "width" | "height" | "both" => {
            for r in &mut items {
                r.size[a] = reference.size[a];
                if action == "both" {
                    r.size = reference.size
                }
            }
        }
        "align_grid" | "size_grid" => {
            for r in &mut items {
                for (i, step) in grid.iter().enumerate() {
                    if action == "align_grid" {
                        r.start[i] = (r.start[i] / step).round() * step
                    } else {
                        r.size[i] = (r.size[i] / step).round().max(1.) * step
                    }
                }
            }
        }
        "fit" => {
            for r in &mut items {
                let (f, i) = find(&mut file.root, &r.name).ok_or("missing control")?;
                let v = describe(&f.children[i])?;
                let caption = v["Caption"]
                    .as_str()
                    .or_else(|| v["Value"].as_str())
                    .ok_or("no text to fit")?;
                let pt = v["Font"]
                    .as_str()
                    .and_then(|v| v.split_whitespace().next()?.parse::<f64>().ok())
                    .unwrap_or(8.25);
                let pad = if v["kind"] == "Label" { 2. } else { 16. };
                r.size = [
                    (caption.chars().count() as f64 * pt * 0.62 + pad).ceil(),
                    (1.5 * pt + pad * 0.5).ceil(),
                ];
            }
        }
        "center_x" | "center_y" => {
            let start = items
                .iter()
                .map(|r| r.start[a])
                .fold(f64::INFINITY, f64::min);
            let end = items
                .iter()
                .map(|r| r.end(a))
                .fold(f64::NEG_INFINITY, f64::max);
            for r in &mut items {
                r.start[a] += (size[a] - end - start) / 2.;
            }
        }
        "arrange_bottom" | "arrange_right" => {
            items.sort_by(|r, s| r.start[a].total_cmp(&s.start[a]));
            let mut offset = size[a] - g;
            for r in items.iter_mut().rev() {
                r.size = reference.size;
                r.start[a] = offset - r.size[a];
                r.start[1 - a] = size[1 - a] - grid[1 - a] - r.size[1 - a];
                offset = r.start[a] - g;
            }
        }
        other => {
            let which = other
                .strip_prefix("horizontal_")
                .or_else(|| other.strip_prefix("vertical_"))
                .ok_or("unknown format command")?;
            if items.len() < 2 {
                return Err("select at least two controls".into());
            }
            items.sort_by(|r, s| r.start[a].total_cmp(&s.start[a]));
            let total: f64 = items.iter().map(|r| r.size[a]).sum();
            let mut cursor = items[0].start[a];
            let gap = (items.last().unwrap().end(a) - cursor - total) / (items.len() - 1) as f64;
            for (i, r) in items.iter_mut().enumerate() {
                match which {
                    "equal" => {
                        r.start[a] = cursor;
                        cursor = r.end(a) + gap
                    }
                    "remove" => {
                        r.start[a] = cursor;
                        cursor = r.end(a)
                    }
                    "increase" => r.start[a] += i as f64 * g,
                    "decrease" => r.start[a] -= i as f64 * g,
                    _ => return Err("unknown spacing command".into()),
                }
            }
        }
    }
    for r in items {
        let (f, i) = find(&mut file.root, &r.name).ok_or("missing control")?;
        place(
            &mut f.children[i],
            &json!({"left":r.start[0],"top":r.start[1],"width":r.size[0],"height":r.size[1]}),
        )?;
    }
    Ok(())
}
