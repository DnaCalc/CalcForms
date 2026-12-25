//! Pictures by their content. A form holds a picture as an [`ImageHandle`]; the program that draws
//! the form asks here for its bytes, which are the picture file that the form saved.

use crate::scene::ImageHandle;
use std::collections::BTreeMap;
use std::sync::{Arc, Mutex, PoisonError};

#[derive(Clone, Copy, Debug, Eq, PartialEq)]
pub enum PictureKind {
    Bmp,
    Gif,
    Jpeg,
    Png,
    Icon,
    /// Windows metafiles: drawing orders, not pixels.
    Wmf,
    Emf,
    /// Only from [`Picture::keep_svg`]: MSForms holds none.
    Svg,
}

#[derive(Clone, Debug, PartialEq)]
pub struct Picture {
    pub handle: ImageHandle,
    pub kind: PictureKind,
    pub bytes: Vec<u8>,
    /// The natural size in points. A pixel is 0.75 points.
    pub width: f32,
    pub height: f32,
}

static PICTURES: Mutex<BTreeMap<u64, Arc<Picture>>> = Mutex::new(BTreeMap::new());

impl Picture {
    /// Keeps the picture file `bytes`, or `None` when it is of no kind that a form can hold.
    #[must_use]
    pub fn keep(bytes: &[u8]) -> Option<(ImageHandle, Arc<Picture>)> {
        let handle = number(bytes);
        let picture = Self::read(ImageHandle(handle), bytes)?;
        Some(Self::store(picture))
    }
    /// Keeps a picture for an application's own windows, which a program that shows web pictures
    /// draws. The size is in points.
    #[must_use]
    pub fn keep_svg(source: &str, width: f32, height: f32) -> (ImageHandle, Arc<Picture>) {
        Self::store(Self {
            handle: ImageHandle(number(source.as_bytes())),
            kind: PictureKind::Svg,
            bytes: source.into(),
            width,
            height,
        })
    }

    fn store(picture: Self) -> (ImageHandle, Arc<Picture>) {
        let handle = picture.handle;
        let mut pictures = PICTURES.lock().unwrap_or_else(PoisonError::into_inner);
        let kept = pictures
            .entry(handle.0)
            .or_insert_with(|| Arc::new(picture));
        (handle, kept.clone())
    }

    #[must_use]
    pub fn of(handle: ImageHandle) -> Option<Arc<Picture>> {
        let pictures = PICTURES.lock().unwrap_or_else(PoisonError::into_inner);
        pictures.get(&handle.0).cloned()
    }

    fn read(handle: ImageHandle, bytes: &[u8]) -> Option<Self> {
        let (kind, width, height) = measure(bytes)?;
        (width > 0.0 && height > 0.0).then(|| Self {
            handle,
            kind,
            bytes: bytes.to_vec(),
            width,
            height,
        })
    }

    /// The number and the size in thousandths of a point, as the VBA class `OxPicture` reads them.
    #[must_use]
    pub fn text(&self) -> String {
        let [width, height] = [self.width, self.height].map(|side| (side * 1000.0) as i64);
        format!("{};{width};{height}", self.handle.0)
    }

    /// The MIME type for a program that shows web pictures, `None` for a metafile.
    #[must_use]
    pub fn mime(&self) -> Option<&'static str> {
        Some(match self.kind {
            PictureKind::Bmp => "image/bmp",
            PictureKind::Gif => "image/gif",
            PictureKind::Jpeg => "image/jpeg",
            PictureKind::Png => "image/png",
            PictureKind::Icon => "image/x-icon",
            PictureKind::Svg => "image/svg+xml",
            PictureKind::Wmf | PictureKind::Emf => return None,
        })
    }
}

/// A picture's number, from its content.
fn number(bytes: &[u8]) -> u64 {
    // FNV-1a, in the 53 bits that every number format on the way keeps.
    let hash = bytes.iter().fold(0xcbf2_9ce4_8422_2325_u64, |hash, byte| {
        (hash ^ u64::from(*byte)).wrapping_mul(0x0100_0000_01b3)
    });
    (hash >> 11).max(1)
}

fn measure(bytes: &[u8]) -> Option<(PictureKind, f32, f32)> {
    let u16_at = |at: usize| Some(u16::from_le_bytes(bytes.get(at..at + 2)?.try_into().ok()?));
    let i16_at = |at: usize| u16_at(at).map(|value| f32::from(value as i16));
    let i32_at = |at: usize| Some(i32::from_le_bytes(bytes.get(at..at + 4)?.try_into().ok()?));
    let be16_at = |at: usize| Some(u16::from_be_bytes(bytes.get(at..at + 2)?.try_into().ok()?));
    let pixels = |kind, width: u32, height: u32| (kind, width as f32 * 0.75, height as f32 * 0.75);
    Some(match bytes {
        [b'B', b'M', ..] => {
            // A BITMAPCOREHEADER has 12 bytes and 16-bit sizes. A negative height is top-down.
            let (width, height) = if i32_at(14)? == 12 {
                (u16_at(18)?.into(), u16_at(20)?.into())
            } else {
                (i32_at(18)?.unsigned_abs(), i32_at(22)?.unsigned_abs())
            };
            pixels(PictureKind::Bmp, width, height)
        }
        [b'G', b'I', b'F', b'8', ..] => {
            pixels(PictureKind::Gif, u16_at(6)?.into(), u16_at(8)?.into())
        }
        [0x89, b'P', b'N', b'G', ..] => {
            pixels(PictureKind::Png, be16_at(18)?.into(), be16_at(22)?.into())
        }
        [0xff, 0xd8, ..] => {
            let mut at = 2;
            loop {
                if *bytes.get(at)? != 0xff {
                    return None;
                }
                let marker = *bytes.get(at + 1)?;
                match marker {
                    // Fill bytes, and markers without a length.
                    0xff => at += 1,
                    0x01 | 0xd0..=0xd8 => at += 2,
                    0xc0..=0xcf if !matches!(marker, 0xc4 | 0xc8 | 0xcc) => {
                        break pixels(
                            PictureKind::Jpeg,
                            be16_at(at + 7)?.into(),
                            be16_at(at + 5)?.into(),
                        );
                    }
                    _ => at += 2 + usize::from(be16_at(at + 2)?),
                }
            }
        }
        [0, 0, 1 | 2, 0, count, ..] if *count > 0 => {
            // A size of 0 stands for 256.
            let side = |value: u8| if value == 0 { 256 } else { value.into() };
            pixels(
                PictureKind::Icon,
                side(*bytes.get(6)?),
                side(*bytes.get(7)?),
            )
        }
        [0xd7, 0xcd, 0xc6, 0x9a, ..] => {
            let per_inch = f32::from(u16_at(14)?.max(1));
            let points = |from: usize, to: usize| {
                Some((i16_at(to)? as i32 - i16_at(from)? as i32).abs() as f32 * 72.0 / per_inch)
            };
            (PictureKind::Wmf, points(6, 10)?, points(8, 12)?)
        }
        [1, 0, 0, 0, ..] if bytes.get(40..44)? == b" EMF" => {
            // The frame is in hundredths of a millimetre.
            let points = |from: usize, to: usize| {
                Some((i32_at(to)? as f32 - i32_at(from)? as f32).abs() * 72.0 / 2540.0)
            };
            (PictureKind::Emf, points(24, 32)?, points(28, 36)?)
        }
        _ => return None,
    })
}

/// Decode the first frame only. Read container dimensions before allocating
/// pixel storage and reject oversize embedded images on both backends.
#[cfg(feature = "pictures")]
pub fn pixels(data: &[u8]) -> Option<image::RgbaImage> {
    if data.len() > 16_000_000 {
        return None;
    }
    let mut reader = image::ImageReader::new(std::io::Cursor::new(data))
        .with_guessed_format()
        .ok()?;
    let mut limits = image::Limits::default();
    limits.max_image_width = Some(4096);
    limits.max_image_height = Some(4096);
    limits.max_alloc = Some(64 * 1024 * 1024);
    reader.limits(limits);
    Some(reader.decode().ok()?.into_rgba8())
}
#[cfg(feature = "pictures")]
pub fn opaque_bitmap(data: &[u8]) -> Option<Vec<u8>> {
    let rgb = image::DynamicImage::ImageRgba8(pixels(data)?).into_rgb8();
    let mut out = std::io::Cursor::new(Vec::new());
    rgb.write_to(&mut out, image::ImageFormat::Bmp).ok()?;
    Some(out.into_inner())
}

#[cfg(test)]
mod tests {
    use super::*;

    fn size(bytes: &[u8]) -> Option<(PictureKind, f32, f32)> {
        Picture::keep(bytes).map(|(handle, picture)| {
            assert_eq!(Picture::of(handle).as_deref(), Some(&*picture));
            (picture.kind, picture.width, picture.height)
        })
    }

    #[test]
    fn an_svg_is_kept_with_the_size_that_it_is_given() {
        let source = "<svg xmlns='http://www.w3.org/2000/svg'/>";
        assert_eq!(size(source.as_bytes()), None);
        let (handle, picture) = Picture::keep_svg(source, 24.0, 12.0);
        assert_eq!(Picture::of(handle), Some(picture.clone()));
        assert_eq!(picture.text(), format!("{};24000;12000", handle.0));
        assert_eq!(picture.mime(), Some("image/svg+xml"));
    }

    #[test]
    fn each_kind_gives_its_natural_size() {
        let mut bmp = b"BM".to_vec();
        bmp.resize(14, 0);
        for number in [40_i32, 20, -8] {
            bmp.extend(number.to_le_bytes());
        }
        assert_eq!(size(&bmp), Some((PictureKind::Bmp, 15.0, 6.0)));
        assert_eq!(
            size(b"GIF89a\x10\x00\x04\x00"),
            Some((PictureKind::Gif, 12.0, 3.0))
        );
        assert_eq!(
            size(b"\xff\xd8\xff\xe0\x00\x04ab\xff\xc0\x00\x0b\x08\x00\x20\x00\x40"),
            Some((PictureKind::Jpeg, 48.0, 24.0))
        );
        assert_eq!(
            size(&[0, 0, 1, 0, 1, 0, 32, 0]),
            Some((PictureKind::Icon, 24.0, 192.0))
        );
        let mut wmf = vec![0xd7, 0xcd, 0xc6, 0x9a, 0, 0];
        for number in [0_i16, 0, 1440, 720, 1440] {
            wmf.extend(number.to_le_bytes());
        }
        assert_eq!(size(&wmf), Some((PictureKind::Wmf, 72.0, 36.0)));
        assert_eq!(size(b"not a picture"), None);
        assert_eq!(size(b"\xff\xd8\xff"), None);
    }
}
