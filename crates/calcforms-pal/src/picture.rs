//! Pictures by their content. A form holds a picture as an [`ImageHandle`]; the program that draws
//! the form asks here for its bytes, which are the picture file that the form saved.

use crate::scene::ImageHandle;
use std::collections::BTreeMap;
use std::sync::{Arc, Mutex, MutexGuard, PoisonError};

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

/// The most bytes that all pictures kept take together. The one that was not asked for the
/// longest goes first.
const MOST_BYTES: usize = if usize::BITS > 32 { 1 << 29 } else { 1 << 27 };
/// The largest side in points, so that a VBA `Long` holds it in thousandths.
const LONGEST_SIDE: f32 = 2_000_000.0;

static PICTURES: Mutex<Pictures> = Mutex::new(Pictures {
    kept: BTreeMap::new(),
    bytes: 0,
    turn: 0,
});

struct Pictures {
    /// Each picture with the turn in which it was last asked for.
    kept: BTreeMap<u64, (Arc<Picture>, u64)>,
    bytes: usize,
    turn: u64,
}

impl Pictures {
    fn get(&mut self, handle: u64) -> Option<Arc<Picture>> {
        let (picture, used) = self.kept.get_mut(&handle)?;
        self.turn += 1;
        *used = self.turn;
        Some(picture.clone())
    }

    fn keep(&mut self, mut picture: Picture) -> Arc<Picture> {
        // Two pictures can have one number: a drawing in two sizes, or files made to.
        while let Some(known) = self.get(picture.handle.0) {
            if picture == *known {
                return known;
            }
            picture.handle.0 = picture.handle.0 % MOST_NUMBER + 1;
        }
        self.bytes += picture.bytes.len();
        self.turn += 1;
        let picture = Arc::new(picture);
        self.kept
            .insert(picture.handle.0, (picture.clone(), self.turn));
        while self.bytes > MOST_BYTES && self.kept.len() > 1 {
            let oldest = self.kept.iter().min_by_key(|(_, (_, used))| *used);
            let Some(oldest) = oldest.map(|(handle, _)| *handle) else {
                break;
            };
            if let Some((gone, _)) = self.kept.remove(&oldest) {
                self.bytes -= gone.bytes.len();
            }
        }
        picture
    }
}

impl Picture {
    /// Keeps the picture file `bytes`, or `None` when it is of no kind that a form can hold.
    #[must_use]
    pub fn keep(bytes: &[u8]) -> Option<(ImageHandle, Arc<Picture>)> {
        let handle = number(bytes);
        let picture = Self::read(ImageHandle(handle), bytes)?;
        Some(Self::store(picture))
    }
    /// Keeps a picture for an application's own windows, which a program that shows web pictures
    /// draws. The size is in points; a side that is none counts as one point.
    #[must_use]
    pub fn keep_svg(source: &str, width: f32, height: f32) -> (ImageHandle, Arc<Picture>) {
        let [width, height] = [width, height].map(|side| if is_side(side) { side } else { 1.0 });
        Self::store(Self {
            handle: ImageHandle(number(source.as_bytes())),
            kind: PictureKind::Svg,
            bytes: source.into(),
            width,
            height,
        })
    }

    /// Whether [`Picture::keep`] would keep the picture file `bytes`.
    #[must_use]
    pub fn is_known(bytes: &[u8]) -> bool {
        Self::read(ImageHandle(0), bytes).is_some()
    }

    fn store(picture: Self) -> (ImageHandle, Arc<Picture>) {
        let kept = pictures().keep(picture);
        (kept.handle, kept)
    }

    #[must_use]
    pub fn of(handle: ImageHandle) -> Option<Arc<Picture>> {
        pictures().get(handle.0)
    }

    fn read(handle: ImageHandle, bytes: &[u8]) -> Option<Self> {
        let (kind, width, height) = measure(bytes)?;
        (is_side(width) && is_side(height) && bytes.len() <= MOST_BYTES).then(|| Self {
            handle,
            kind,
            bytes: bytes.to_vec(),
            width,
            height,
        })
    }

    /// The number and the size in thousandths of a point, as the VBA class `OxPicture` reads them, and for all but a bitmap
    /// the `Type` of a StdPicture.
    #[must_use]
    pub fn text(&self) -> String {
        let [width, height] = [self.width, self.height].map(|side| (side * 1000.0) as i64);
        let kind = match self.kind {
            PictureKind::Wmf => ";2",
            PictureKind::Icon => ";3",
            PictureKind::Emf => ";4",
            _ => "",
        };
        format!("{};{width};{height}{kind}", self.handle.0)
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

fn pictures() -> MutexGuard<'static, Pictures> {
    PICTURES.lock().unwrap_or_else(PoisonError::into_inner)
}

fn is_side(points: f32) -> bool {
    points > 0.0 && points <= LONGEST_SIDE
}

const MOST_NUMBER: u64 = (1 << 53) - 1;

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
    let be32_at = |at: usize| Some(u32::from_be_bytes(bytes.get(at..at + 4)?.try_into().ok()?));
    let pixels = |kind, width: u32, height: u32| (kind, width as f32 * 0.75, height as f32 * 0.75);
    Some(match bytes {
        [b'B', b'M', ..] => {
            // A BITMAPCOREHEADER has 12 bytes and 16-bit sizes. A negative height is top-down.
            let (width, height) = match i32_at(14)? {
                12 => (u16_at(18)?.into(), u16_at(20)?.into()),
                // The headers from 16 bytes on have 32-bit sizes at the same places.
                16.. => (u32::try_from(i32_at(18)?).ok()?, i32_at(22)?.unsigned_abs()),
                _ => return None,
            };
            pixels(PictureKind::Bmp, width, height)
        }
        [b'G', b'I', b'F', b'8', ..] => {
            pixels(PictureKind::Gif, u16_at(6)?.into(), u16_at(8)?.into())
        }
        [0x89, b'P', b'N', b'G', b'\r', b'\n', 0x1a, b'\n', 0, 0, 0, 13, b'I', b'H', b'D', b'R', ..] => {
            pixels(PictureKind::Png, be32_at(16)?, be32_at(20)?)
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
                    // The end, or the pixels: no size came before them.
                    0xd9 | 0xda => return None,
                    0xc0..=0xcf if !matches!(marker, 0xc4 | 0xc8 | 0xcc) => {
                        if be16_at(at + 2)? < 8 {
                            return None;
                        }
                        break pixels(
                            PictureKind::Jpeg,
                            be16_at(at + 7)?.into(),
                            be16_at(at + 5)?.into(),
                        );
                    }
                    // The length counts its own two bytes.
                    _ => match be16_at(at + 2)? {
                        0 | 1 => return None,
                        length => at += 2 + usize::from(length),
                    },
                }
            }
        }
        [0, 0, 1 | 2, 0, low, high, ..] if (*low, *high) != (0, 0) => {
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
        // A picture says a size that no form can show, or none.
        let png = |width: u32, height: u32| {
            let mut png = b"\x89PNG\r\n\x1a\n\0\0\0\x0dIHDR".to_vec();
            png.extend(width.to_be_bytes());
            png.extend(height.to_be_bytes());
            png.extend([8, 6, 0, 0, 0]);
            png
        };
        assert_eq!(size(&png(64, 32)), Some((PictureKind::Png, 48.0, 24.0)));
        assert_eq!(size(&png(u32::MAX, u32::MAX)), None);
        assert_eq!(size(&png(0, 32)), None);
        assert_eq!(size(b"not a picture"), None);
        assert_eq!(size(b"\xff\xd8\xff"), None);
    }
}
