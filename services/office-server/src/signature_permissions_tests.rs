use super::{author_equivalent, transition};
use serde_json::json;

#[test]
fn removal_and_content_change_are_separate_transactions() {
    let original = json!({"kind":"document","blocks":[{"text":"original"}],
        "nativeSignature":{"partNames":["_xmlsignatures/sig1.xml"],"graphErrors":[]}});
    let mut removed = original.clone();
    removed
        .as_object_mut()
        .expect("fixture is an object")
        .remove("nativeSignature");
    assert!(
        transition(&original, &removed).expect("source-only removal is valid"),
        "signature removal requires Manage"
    );
    let mut changed = removed.clone();
    changed["blocks"][0]["text"] = json!("changed");
    assert!(
        transition(&original, &changed).is_err(),
        "removal cannot conceal a simultaneous author edit"
    );
    assert!(
        !transition(&removed, &changed).expect("unsigned editing is valid"),
        "ordinary editing has no signature Manage requirement"
    );
}

#[test]
fn caches_and_local_view_are_not_author_changes_but_metadata_is() {
    let before = json!({"kind":"workbook","sheets":[{"id":"s","cells":{"0:0":{"formula":"=1+1","value":2,"dataType":"number"}}}]});
    let mut after = before.clone();
    after["sheets"][0]["cells"]["0:0"]["value"] = json!(3);
    assert!(
        author_equivalent(&before, &after).expect("bounded comparison"),
        "formula cache updates do not change the signed expression"
    );
    after["sheets"][0]["cells"]["0:0"]["formula"] = json!("=1+2");
    assert!(
        !author_equivalent(&before, &after).expect("bounded comparison"),
        "formula author input remains protected"
    );
    let doc = json!({"kind":"document","blocks":[]});
    let mut zoomed = doc.clone();
    zoomed["metadata"] = json!({"documentZoomRatio":2});
    assert!(
        author_equivalent(&doc, &zoomed).expect("bounded comparison"),
        "local zoom is not signed author content"
    );
    zoomed["metadata"]["customAuthor"] = json!("value");
    assert!(
        !author_equivalent(&doc, &zoomed).expect("bounded comparison"),
        "unknown author metadata must remain protected"
    );
}

#[test]
fn broken_origins_still_lock_content() {
    let original = json!({"kind":"document","blocks":[],"nativeSignature":{"partNames":[],"graphErrors":["orphan origin"]}});
    let mut next = original.clone();
    next["blocks"] = json!([{"text":"tamper"}]);
    assert!(
        transition(&original, &next).is_err(),
        "damaged signature graphs cannot unlock author editing"
    );
}
