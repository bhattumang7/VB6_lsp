//! The place of a list or combo box once its window exists.

use vb6_formats::frm::BeginBlock;

use std::collections::HashMap;

use super::class::Class;
use super::record::Context;
use super::scale::Environment;
use super::value::{self, Companions};
use super::FormError;

/// The furthest a window reaches, in pixels, either way from the origin.
const FURTHEST_PIXEL: i32 = 0x3FFF;
/// The narrowest a simple combo box gets, in pixels.
const NARROWEST_COMBO: i32 = 26;
/// The least height of a file list, in pixels.
const LEAST_FILE_LIST_HEIGHT: i32 = 20;

/// The nearest whole number of pixels, halves away from zero.
fn pixels(twips: i32, per_pixel: i32) -> i32 {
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
}

/// The control of `block` with its window at `twips`, if it is aligned.
pub fn aligned<'a>(
    class: &Class,
    block: &'a BeginBlock,
    twips: [i32; 4],
    environment: &Environment,
    companions: &Companions<'_>,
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
    let window = [
        at(twips[0], x),
        at(twips[1], y),
        at(twips[2], x),
        at(twips[3], y),
    ];
    Ok(Some(Aligned {
        block,
        window,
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

    let order = |a: &Aligned<'_>| {
        let [left, top, width, height] = a.window;
        match a.side {
            Side::Top => top,
            Side::Bottom => -(top + height),
            Side::Left => left,
            Side::Right => -(left + width),
        }
    };
    controls.sort_by_key(|a| (a.side, order(a)));
    let tied = controls.iter().enumerate().any(|(i, a)| {
        controls[i + 1..].iter().any(|b| {
            a.side == b.side
                && (order(a) == order(b) || a.side == Side::Bottom && a.window[1] == b.window[1])
        })
    });
    if tied {
        unimplemented!(
            "order aligned controls that share an edge, which follows the stacking of their windows"
        );
    }

    let (mut left, mut top, mut right, mut bottom) = (0, 0, area.width, area.height);
    Ok(controls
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
            (std::ptr::from_ref(a.block), window)
        })
        .collect())
}
