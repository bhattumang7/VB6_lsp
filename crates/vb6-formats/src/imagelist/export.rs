//! File names and the JSON index of exported image lists.

use serde_json::{json, Value};

use super::{ImageList, ImageListOutcome, ListImage};

/// Relative path of the PNG file of one image: `<list>/<index>[_<key>].png`.
pub fn image_file_name(list_name: &str, image: &ListImage) -> String {
    let key = image.key.as_deref().map(|k| format!("_{}", sanitize(k))).unwrap_or_default();
    format!("{}/{:03}{}.png", sanitize(list_name), image.index, key)
}

/// Keep letters, digits, `_`, `-` and `.`; anything else becomes `_`.
fn sanitize(text: &str) -> String {
    text.chars()
        .map(|c| if c.is_alphanumeric() || matches!(c, '_' | '-' | '.') { c } else { '_' })
        .collect()
}

/// The JSON index of a resource file's image lists. With `files` each image names its PNG file.
pub fn index_json(source: &str, outcomes: &[ImageListOutcome], files: bool) -> Value {
    let lists: Vec<Value> = outcomes
        .iter()
        .map(|o| match &o.list {
            Ok(list) => list_json(&o.name, list, files),
            Err(e) => json!({ "name": o.name, "error": e.to_string() }),
        })
        .collect();
    json!({ "source": source, "lists": lists })
}

fn list_json(name: &str, list: &ImageList, files: bool) -> Value {
    let images: Vec<Value> = list
        .images
        .iter()
        .map(|image| {
            let mut entry = json!({ "index": image.index, "key": image.key });
            if files {
                entry["file"] = json!(image_file_name(name, image));
            }
            entry
        })
        .collect();
    json!({
        "name": name,
        "count": list.header.count,
        "width": list.header.width,
        "height": list.header.height,
        "bits_per_pixel": list.bits_per_pixel,
        "has_mask": list.header.has_mask(),
        "transparency": list.transparency.as_str(),
        "declared": {
            "image_size": list.properties.image_size.map(|(w, h)| json!([w, h])),
            "color_depth": list.properties.color_depth,
            "transparent_color": list.properties.transparent_color,
        },
        "unknown_transparent_color": list.unknown_transparent_colour,
        "keyed": !list.properties.keys.is_empty(),
        "extra_keys": list.extra_keys.iter().map(|(i, k)| json!({ "index": i, "key": k })).collect::<Vec<_>>(),
        "images": images,
    })
}
