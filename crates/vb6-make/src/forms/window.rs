//! The place of a list or combo box once its window exists.

use vb6_formats::frm::BeginBlock;

use std::collections::HashMap;

use super::class::Class;
use super::record::Context;
use super::scale::Environment;
use super::value::{self, Files};
use super::FormError;

/// The furthest a window reaches, in pixels, either way from the origin.
const FURTHEST_PIXEL: i32 = 0x3FFF;
/// The narrowest a simple combo box gets, in pixels.
const NARROWEST_COMBO: i32 = 26;
/// The least height of a file list, in pixels.
const LEAST_FILE_LIST_HEIGHT: i32 = 20;

/// The nearest whole number of pixels, halves away from zero.
pub fn pixels(twips: i32, per_pixel: i32) -> i32 {
    let half = per_pixel >> 1;
    let biased = if twips < 0 {
        twips.wrapping_sub(half)
    } else {
        twips.wrapping_add(half)
    };
    biased / per_pixel
}

/// Make the stored numbers follow a window that is moved after loading: each one
/// that stands for another pixel than the window's becomes the window's, in whole
/// pixels; the others keep what they were.
pub fn follow(twips: &mut [i32; 4], window: [i32; 4], environment: &Environment) {
    let x = environment.twips_per_pixel_x;
    let y = environment.twips_per_pixel_y;
    for ((value, at), per_pixel) in twips.iter_mut().zip(window).zip([x, y, x, y]) {
        if pixels(*value, per_pixel) != at {
            *value = per_pixel * at;
        }
    }
}

/// Where a window is created for a position in pixels: no further from the origin
/// than window positions reach when a window is made.
pub fn within_reach(pixel: i32) -> i32 {
    pixel.clamp(-FURTHEST_PIXEL - 1, FURTHEST_PIXEL)
}

/// The furthest a window can be moved to, in pixels, on the far and the near side.
const FURTHEST_MOVE: (i64, i64) = (i16::MIN as i64, i16::MAX as i64);

/// The moves a control went through after it was read, in pixels, in turn.
#[derive(Debug, Clone, Default)]
pub struct Moved(Vec<[i32; 2]>);

/// Where the moves of a window end, and where it was after the last of them that it
/// could not follow all the way.
struct Travelled {
    at: [i32; 2],
    stopped: Option<[i32; 2]>,
}

impl Moved {
    /// Add a move of `by` pixels.
    pub fn push(&mut self, by: [i32; 2]) {
        self.0.push(by);
    }

    /// Where the pixel `from` along `side` (0 across, 1 down) is after the moves.
    /// What has a window stops at each step no further than it can be moved to;
    /// drawn positions are 32-bit numbers that wrap.
    pub fn apply(&self, side: usize, from: i32, windowed: bool) -> i32 {
        if windowed {
            let mut at = [0; 2];
            at[side] = from;
            self.travel(at).at[side]
        } else {
            self.0.iter().fold(from, |at, by| at.wrapping_add(by[side]))
        }
    }

    fn travel(&self, from: [i32; 2]) -> Travelled {
        let (near, far) = FURTHEST_MOVE;
        let mut travelled = Travelled {
            at: from,
            stopped: None,
        };
        for by in &self.0 {
            let asked = [0, 1].map(|side| i64::from(travelled.at[side]) + i64::from(by[side]));
            travelled.at = asked.map(|to| to.clamp(near, far) as i32);
            if asked != travelled.at.map(i64::from) {
                travelled.stopped = Some(travelled.at);
            }
        }
        travelled
    }
}

/// Move a control while its form loads, and say whether that changed its numbers.
///
/// What has no window of its own takes its new place, all four numbers in whole
/// pixels. A `windowed` control starts from the window as created, which is within
/// reach and no larger than the reach either way, and its numbers stay as they were
/// read for as long as the window goes where it is moved to. A move that stops short
/// makes all four those of the window as it then is.
pub fn move_control(
    twips: &mut [i32; 4],
    moved: &Moved,
    windowed: bool,
    environment: &Environment,
) -> bool {
    let x = environment.twips_per_pixel_x;
    let y = environment.twips_per_pixel_y;
    let [left, top, width, height] = *twips;
    let position = [pixels(left, x), pixels(top, y)];
    let mut size = [pixels(width, x), pixels(height, y)];
    let at = if windowed {
        size = size.map(|s| s.min(FURTHEST_PIXEL));
        match moved.travel(position.map(within_reach)).stopped {
            Some(at) => at,
            None => return false,
        }
    } else {
        [0, 1].map(|side| moved.apply(side, position[side], false))
    };
    *twips = [
        at[0].wrapping_mul(x),
        at[1].wrapping_mul(y),
        size[0].wrapping_mul(x),
        size[1].wrapping_mul(y),
    ];
    true
}

/// A simple combo box, a list with `IntegralHeight` and a file list are moved once
/// more after loading, and follow the height their window then takes. Every other
/// list and combo box keeps what the designer section says.
pub fn settle(
    twips: &mut [i32; 4],
    class: &Class,
    block: &BeginBlock,
    context: &Context<'_>,
) -> Result<(), FormError> {
    let line = |name| value::find(block, name, context.companions);
    let (narrowest, least) = match class.name {
        "ComboBox" => {
            if line("Style").map(|v| v.integer()).transpose()? != Some(1) {
                return Ok(());
            }
            (NARROWEST_COMBO, 0)
        }
        "ListBox" => {
            if !line("IntegralHeight")
                .map(|v| v.boolean())
                .transpose()?
                .unwrap_or(true)
            {
                return Ok(());
            }
            (0, 0)
        }
        "FileListBox" => (0, LEAST_FILE_LIST_HEIGHT),
        _ => return Ok(()),
    };
    let index = line("Index").map(|v| v.short()).transpose()?;
    let window = context
        .environment
        .list_windows
        .iter()
        .find(|w| w.control.eq_ignore_ascii_case(&block.name) && w.index == index)
        .ok_or_else(|| FormError::MissingListWindow {
            control: block.name.clone(),
        })?;

    let x = context.environment.twips_per_pixel_x;
    let y = context.environment.twips_per_pixel_y;
    let [left, top, width, height] = twips;
    if pixels(*height, y) < least {
        *height = y * least;
    }
    if pixels(*height, y) < window.minimum_height {
        *height = y * window.minimum_height;
    }
    if pixels(*width, x) < narrowest {
        *width = x * narrowest;
    }

    // A position or size out of reach is brought back to the last one within it; sizes
    // are turned back into twips with the vertical unit, across as well.
    let mut at = [0; 4];
    for (i, (value, per_pixel, back)) in [(left, x, x), (top, y, y), (width, x, y), (height, y, y)]
        .into_iter()
        .enumerate()
    {
        let position = i < 2;
        at[i] = pixels(*value, per_pixel);
        let low = if position { -FURTHEST_PIXEL - 1 } else { 0 };
        if !(low..=FURTHEST_PIXEL).contains(&at[i]) {
            at[i] = at[i].clamp(low, FURTHEST_PIXEL);
            *value = back * at[i];
        }
    }
    // A window that has the size asked for is not moved.
    if window.height != at[3] {
        follow(
            twips,
            [at[0], at[1], at[2], window.height],
            context.environment,
        );
    }
    Ok(())
}

/// The width and height in pixels that the data of a bitmap, GIF or JPEG gives.
fn picture_pixels(data: &[u8]) -> Option<(i32, i32)> {
    let byte = |at: usize| data.get(at).copied();
    let little = |at: usize| Some(i32::from(u16::from_le_bytes([byte(at)?, byte(at + 1)?])));
    let big = |at: usize| Some(i32::from(u16::from_be_bytes([byte(at)?, byte(at + 1)?])));
    let long = |at: usize| {
        let bytes = data.get(at..at + 4)?.try_into().ok()?;
        Some(i32::from_le_bytes(bytes))
    };

    if data.starts_with(b"BM") {
        // The oldest header has 16-bit sizes; a negative height only says that the
        // rows are stored from the top.
        return if long(14)? == 12 {
            Some((little(18)?, little(20)?))
        } else {
            Some((long(18)?, long(22)?.wrapping_abs()))
        };
    }
    if data.starts_with(b"GIF8") {
        return Some((little(6)?, little(8)?));
    }
    if data.starts_with(&[0xFF, 0xD8]) {
        let mut at = 2;
        loop {
            if byte(at)? != 0xFF {
                return None;
            }
            match byte(at + 1)? {
                // A fill byte.
                0xFF => at += 1,
                // Markers without a length.
                0x01 | 0xD0..=0xD8 => at += 2,
                // A start of frame: length, precision, height, width.
                0xC0..=0xC3 | 0xC5..=0xC7 | 0xC9..=0xCB | 0xCD..=0xCF => {
                    return Some((big(at + 7)?, big(at + 5)?));
                }
                0xD9 | 0xDA => return None,
                _ => at += 2 + usize::try_from(big(at + 2)?).ok()?,
            }
        }
    }
    None
}

/// A picture box with `AutoSize`, and an image without `Stretch`, take the size of
/// their picture and border once the form is loaded.
pub fn fit_picture(
    twips: &mut [i32; 4],
    class: &Class,
    block: &BeginBlock,
    context: &Context<'_>,
) -> Result<(), FormError> {
    let line = |name| value::find(block, name, context.companions);
    let flag = |name| {
        line(name)
            .map(|v| v.boolean())
            .transpose()
            .map(|b| b.unwrap_or(false))
    };
    let (is_box, fits) = match class.name {
        "PictureBox" => (true, flag("AutoSize")?),
        "Image" => (false, !flag("Stretch")?),
        _ => return Ok(()),
    };
    if !fits {
        return Ok(());
    }
    let Some(picture) = line("Picture")
        .map(|v| v.picture_data())
        .transpose()?
        .flatten()
    else {
        return Ok(());
    };
    let index = line("Index").map(|v| v.short()).transpose()?;
    let (mut width, mut height) = match picture_pixels(&picture) {
        Some(size) => size,
        None => context
            .environment
            .picture_sizes
            .iter()
            .find(|p| p.control.eq_ignore_ascii_case(&block.name) && p.index == index)
            .map(|p| (p.width, p.height))
            .ok_or_else(|| FormError::MissingPictureSize {
                control: block.name.clone(),
            })?,
    };

    // A picture box has a border unless told otherwise, an image has none; files of
    // version 1 and 2 start out flat.
    let bordered = match line("BorderStyle") {
        Some(v) => v.integer()? != 0,
        None => is_box,
    };
    if bordered {
        let raised = match line("Appearance") {
            Some(v) => v.integer()? != 0,
            None => !context.old_format,
        };
        let thickness = if raised { 4 } else { 2 };
        let (across, down) = if is_box {
            context.environment.window_border
        } else {
            (1, 1)
        };
        width += thickness * across;
        height += thickness * down;
    }

    let x = context.environment.twips_per_pixel_x;
    let y = context.environment.twips_per_pixel_y;
    let [left, top, old_width, old_height] = *twips;
    if (width, height) == (pixels(old_width, x), pixels(old_height, y)) {
        return Ok(());
    }
    let window = [pixels(left, x), pixels(top, y), width, height];
    if is_box {
        follow(twips, window, context.environment);
    } else {
        // An image has no window: all four numbers become whole pixels.
        *twips = [window[0] * x, window[1] * y, width * x, height * y];
    }
    Ok(())
}

/// The side of its form a control is aligned to, in the order they are served.
#[derive(Debug, Clone, Copy, PartialEq, Eq, PartialOrd, Ord)]
enum Side {
    Top,
    Bottom,
    Left,
    Right,
}

/// The window of an aligned control as loaded: left, top, width and height in pixels.
pub struct Aligned<'a> {
    pub block: &'a BeginBlock,
    pub window: [i32; 4],
    side: Side,
    /// Whether the window has been moved from where the control's numbers put it.
    displaced: bool,
}

impl Aligned<'_> {
    /// Whether this control is served before `other`, which was created earlier and is
    /// aligned to the same side. At the same edge the later one comes first; at the
    /// bottom that edge is the upper one, whatever the lower ones are.
    fn precedes(&self, other: &Self) -> bool {
        let [left, top, width, height] = self.window;
        let [other_left, other_top, other_width, other_height] = other.window;
        match self.side {
            Side::Top => top <= other_top,
            Side::Bottom => top + height > other_top + other_height || top == other_top,
            Side::Left => left <= other_left,
            Side::Right => left + width >= other_left + other_width,
        }
    }
}

/// The control of `block` with its window at `twips`, if it is aligned.
pub fn aligned<'a>(
    class: &Class,
    block: &'a BeginBlock,
    twips: [i32; 4],
    moved_to: Option<[i32; 2]>,
    environment: &Environment,
    companions: Files<'_>,
) -> Result<Option<Aligned<'a>>, FormError> {
    if !class.knows("Align") {
        return Ok(None);
    }
    let side = match value::find(block, "Align", companions)
        .map(|v| v.integer())
        .transpose()?
    {
        Some(1) => Side::Top,
        Some(2) => Side::Bottom,
        Some(3) => Side::Left,
        Some(4) => Side::Right,
        _ => return Ok(None),
    };
    let x = environment.twips_per_pixel_x;
    let y = environment.twips_per_pixel_y;
    let at = |value, per_pixel| pixels(value, per_pixel).clamp(-FURTHEST_PIXEL - 1, FURTHEST_PIXEL);
    let [left, top] = [at(twips[0], x), at(twips[1], y)];
    let [to_left, to_top] = moved_to.unwrap_or([left, top]);
    let window = [to_left, to_top, at(twips[2], x), at(twips[3], y)];
    Ok(Some(Aligned {
        block,
        window,
        displaced: [to_left, to_top] != [left, top],
        side,
    }))
}

/// Where the aligned controls of the form `root` end up: the top ones take the upper
/// edge in turn, then the bottom ones the lower edge, each as wide as what is left
/// of the client area, then the left and right ones the sides of what remains, each
/// as high as that. Controls of one side are served from that side inwards. The
/// result is the window of each: left, top, width and height in pixels.
pub fn align<'a>(
    root: &BeginBlock,
    mut controls: Vec<Aligned<'a>>,
    environment: &Environment,
) -> Result<HashMap<*const BeginBlock, [i32; 4]>, FormError> {
    if controls.is_empty() {
        return Ok(HashMap::new());
    }
    let area = environment
        .client_areas
        .iter()
        .find(|a| a.control.eq_ignore_ascii_case(&root.name) && a.index.is_none())
        .ok_or_else(|| FormError::MissingClientArea {
            control: root.name.clone(),
        })?;

    // The windows are served in the order they are stacked, which is the order the
    // controls are created in, and each is put ahead of the first one it precedes.
    let mut ordered: Vec<Aligned<'a>> = Vec::with_capacity(controls.len());
    for a in controls.drain(..) {
        let at = ordered
            .iter()
            .position(|b| a.side < b.side || a.side == b.side && a.precedes(b))
            .unwrap_or(ordered.len());
        ordered.insert(at, a);
    }

    let (mut left, mut top, mut right, mut bottom) = (0, 0, area.width, area.height);
    Ok(ordered
        .into_iter()
        .map(|a| {
            let [_, _, width, height] = a.window;
            let rest = bottom.max(top) - top;
            let window = match a.side {
                Side::Top => {
                    top += height;
                    [left, top - height, right - left, height]
                }
                Side::Bottom => {
                    bottom -= height;
                    [left, bottom, right - left, height]
                }
                Side::Left => {
                    left += width;
                    [left - width, top, width, rest]
                }
                Side::Right => {
                    right -= width;
                    [right, top, width, rest]
                }
            };
            if a.displaced && window == a.window {
                unimplemented!(
                    "the numbers of a moved control that alignment leaves where it already is"
                );
            }
            (std::ptr::from_ref(a.block), window)
        })
        .collect())
}
