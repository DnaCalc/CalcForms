use calcforms_designer::{blank, Designer};
use calcforms_formfile::FormFile;
use image::{ImageFormat, Rgb, RgbImage};
use serde_json::json;

fn sample(kind: ImageFormat) -> Vec<u8> {
    let bitmap = RgbImage::from_pixel(16, 16, Rgb([18, 52, 206]));
    let mut output = std::io::Cursor::new(vec![]);
    if kind == ImageFormat::Ico {
        // PNG inside an icon has to carry the alpha channel.
        image::DynamicImage::ImageRgb8(bitmap)
            .into_rgba8()
            .write_to(&mut output, kind)
            .unwrap();
    } else {
        bitmap.write_to(&mut output, kind).unwrap();
    }
    output.into_inner()
}
#[test]
fn replace_and_clear_without_losing_the_font_or_caption() {
    let mut d = Designer::new(blank("Sample", 300., 240.).unwrap());
    for kind in [
        "Image",
        "Label",
        "CommandButton",
        "ToggleButton",
        "OptionButton",
        "CheckBox",
        "Frame",
    ] {
        d.command(&json!({"op":"add","kind":kind})).unwrap();
    }
    let original = d.show().unwrap();
    let mut names = vec!["Sample".to_string()];
    names.extend(d.file.root.children.iter().map(|n| n.name()));
    for format in [
        ImageFormat::Bmp,
        ImageFormat::Gif,
        ImageFormat::Jpeg,
        ImageFormat::Ico,
    ] {
        let data = sample(format);
        for name in &names {
            d.command(&json!({"op":"set","name":name,"property":"Picture","value":data}))
                .unwrap_or_else(|err| panic!("{format:?} {name}: {err}"));
        }
        let (frm, frx) = d.file.encode().unwrap();
        let file = FormFile::open(&frm, &frx, false).unwrap();
        assert_eq!(file.root.form.picture().unwrap(), Some(data.as_slice()));
        for n in &file.root.children {
            assert_eq!(n.picture().unwrap(), Some(data.as_slice()))
        }
        d = Designer::new(file);
        d.show().unwrap();
    }
    for name in names {
        d.command(&json!({"op":"set","name":name,"property":"Picture","value":""}))
            .unwrap();
    }
    assert_eq!(d.show().unwrap(), original);
}

#[test]
fn png_requires_conversion_and_bad_data_is_atomic() {
    let mut d = Designer::new(blank("Sample", 300., 240.).unwrap());
    let original = d.file.clone();
    let png = sample(ImageFormat::Png);
    for data in [&png, &vec![1, 2, 3]] {
        assert!(d
            .command(&json!({"op":"set","name":"Sample","property":"Picture","value":data}))
            .is_err());
        assert_eq!(d.file, original);
    }
    let bmp = calcforms_pal::picture::opaque_bitmap(&png).unwrap();
    assert!(bmp.starts_with(b"BM"));
    d.command(&json!({"op":"set","name":"Sample","property":"Picture","value":bmp}))
        .unwrap();
    d.command(&json!({"op":"undo"})).unwrap();
    assert_eq!(d.file, original);
}

#[test]
fn a_frame_carries_its_picture_to_another_form() {
    let mut from = Designer::new(blank("AForm", 300., 240.).unwrap());
    let bmp = sample(ImageFormat::Bmp);
    from.command(&json!([{"op":"add","kind":"Frame"},{"op":"add","kind":"Image","parent":"Frame1"},{"op":"set","name":"Image1","property":"Picture","value":bmp}])).unwrap();
    let copy = from.copy(&["Frame1".into()]).unwrap();
    let mut to = Designer::new(blank("BForm", 300., 240.).unwrap());
    to.command(&json!({"op":"paste","source":copy})).unwrap();
    let (frm, frx) = to.file.encode().unwrap();
    let file = FormFile::open(&frm, &frx, false).unwrap();
    let frame = file.root.children[0].nested.as_ref().unwrap();
    assert_eq!(frame.children[0].picture().unwrap(), Some(bmp.as_slice()));
}
