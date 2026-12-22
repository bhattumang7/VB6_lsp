use vb6_formats::res::{ResourceEntry, ResourceId, ResourceType};
use vb6_make::icon::{icon_resources, IconError, IconIds};

/// An image whose header announces `planes` and `bits`.
fn image(length: usize, planes: u16, bits: u16) -> Vec<u8> {
    let mut data: Vec<u8> = (0..length as u8).collect();
    data[12..14].copy_from_slice(&planes.to_le_bytes());
    data[14..16].copy_from_slice(&bits.to_le_bytes());
    data
}

fn icon_file(images: &[Vec<u8>]) -> Vec<u8> {
    let mut out = vec![0, 0, 1, 0, images.len() as u8, 0];
    let mut offset = 6 + 16 * images.len();
    for (i, data) in images.iter().enumerate() {
        out.extend([16 + i as u8, 17, 2, 0, 9, 9, 9, 9]);
        out.extend((data.len() as u32).to_le_bytes());
        out.extend((offset as u32).to_le_bytes());
        offset += data.len();
    }
    out.extend(images.concat());
    out
}

fn parts(entry: &ResourceEntry) -> (ResourceType, ResourceId, u16, Vec<u8>) {
    (entry.resource_type.clone(), entry.name.clone(), entry.language_id, entry.data.clone())
}

#[test]
fn images_then_group_with_running_numbers() {
    let images = [image(16, 1, 4), image(20, 1, 32)];
    let mut ids = IconIds { groups: 2, images: 5 };
    let resources = icon_resources(&icon_file(&images), &mut ids).unwrap();
    assert_eq!(ids, IconIds { groups: 3, images: 7 });
    let group = vec![
        0, 0, 1, 0, 2, 0, //
        16, 17, 2, 0, 1, 0, 4, 0, 16, 0, 0, 0, 0x36, 0x75, //
        17, 17, 2, 0, 1, 0, 32, 0, 20, 0, 0, 0, 0x37, 0x75,
    ];
    assert_eq!(
        resources.iter().map(parts).collect::<Vec<_>>(),
        vec![
            (ResourceType::Icon, ResourceId::Id(30006), 0, images[0].clone()),
            (ResourceType::Icon, ResourceId::Id(30007), 0, images[1].clone()),
            (ResourceType::GroupIcon, ResourceId::Id(3), 0, group),
        ]
    );
}

#[test]
fn stored_picture_headers_are_skipped() {
    let file = icon_file(&[image(16, 1, 8)]);
    let mut wrapped = b"lt\0\0\x26\0\0\0lt\0\0\x26\0\0\0".to_vec();
    wrapped.extend(&file);
    let parts_of = |data: &[u8]| {
        icon_resources(data, &mut IconIds::default()).unwrap().iter().map(parts).collect::<Vec<_>>()
    };
    assert_eq!(parts_of(&wrapped), parts_of(&file));
}

#[test]
fn an_empty_directory_gives_an_empty_group() {
    let mut ids = IconIds::default();
    let resources = icon_resources(&[0, 0, 1, 0, 0, 0], &mut ids).unwrap();
    assert_eq!(ids, IconIds { groups: 1, images: 0 });
    assert_eq!(
        resources.iter().map(parts).collect::<Vec<_>>(),
        vec![(ResourceType::GroupIcon, ResourceId::Id(1), 0, vec![0, 0, 1, 0, 0, 0])]
    );
}

#[test]
fn damaged_icons() {
    let error = |data: &[u8]| icon_resources(data, &mut IconIds::default()).unwrap_err();
    assert_eq!(error(b"BM\0\0\0\0"), IconError::NotAnIcon);
    assert_eq!(error(&[0]), IconError::Truncated);
    assert_eq!(error(b"lt\0\0"), IconError::Truncated);
    assert_eq!(error(&[0, 0, 1, 0, 1]), IconError::Truncated);
    let file = icon_file(&[image(16, 1, 8)]);
    assert_eq!(error(&file[..21]), IconError::Truncated);
    assert_eq!(error(&file[..file.len() - 1]), IconError::Truncated);
}

#[test]
#[should_panic(expected = "planes and bit count lie past its end")]
fn an_image_shorter_than_its_header_is_not_handled() {
    let mut file = vec![0, 0, 1, 0, 1, 0, 1, 1, 0, 0, 0, 0, 0, 0, 4, 0, 0, 0, 22, 0, 0, 0];
    file.extend([1, 2, 3, 4]);
    let _ = icon_resources(&file, &mut IconIds::default());
}
