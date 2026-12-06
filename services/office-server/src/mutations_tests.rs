use crate::{
    mutations,
    protocol::{Changeset, Mutation, PROTOCOL_VERSION, Path, Segment},
};
use serde_json::{Value, json};

fn key(value: &str) -> Segment {
    Segment::Key(value.into())
}
fn id(value: &str) -> Segment {
    Segment::Id(value.into())
}
fn collection(value: &str) -> Path {
    vec![key("containers"), id(value), key("blocks")]
}
fn text(value: &str) -> Path {
    let mut path = collection(value);
    path.extend([id("a"), key("text")]);
    path
}
fn movement(from: Path, to: Path, author: &str, before: Option<&str>) -> Mutation {
    Mutation::Move {
        path: to,
        from_path: Some(from),
        id: author.into(),
        before_id: before.map(str::to_owned),
        next_id: None,
    }
}
fn prepared(base: &Value, mutations: &[Mutation]) -> (Value, Vec<Mutation>) {
    let mut result = base.clone();
    let mut changes = mutations.to_vec();
    for change in &mut changes {
        mutations::prepare(&result, change).unwrap();
        mutations::apply(&mut result, change).unwrap();
    }
    (result, changes)
}
fn changeset(mutations: Vec<Mutation>, client: &str) -> Changeset {
    Changeset {
        protocol_version: PROTOCOL_VERSION,
        unit_id: "doc".into(),
        client_id: client.into(),
        transaction_id: "transaction".into(),
        user_id: client.into(),
        base_server_revision: 0,
        server_revision: 1,
        mutations,
        timestamp: 1,
        label: None,
    }
}
fn converge(base: &Value, local: &[Mutation], remote: &[Mutation]) -> Value {
    let (mut a, local) = prepared(base, local);
    let (mut b, remote) = prepared(base, remote);
    let left = mutations::rebase(
        local.clone(),
        &[changeset(remote.clone(), "z")],
        ("a", "transaction"),
    )
    .unwrap();
    let right = mutations::rebase(remote, &[changeset(local, "a")], ("z", "transaction")).unwrap();
    for change in &left {
        mutations::apply(&mut b, change).unwrap();
    }
    for change in &right {
        mutations::apply(&mut a, change).unwrap();
    }
    assert_eq!(a, b);
    a
}

#[test]
fn overlapping_shape_geometry_and_legacy_ole_hash_edits_conflict() {
    let shape = [key("sheets"), id("sheet"), key("shapes"), id("shape")];
    let make_set = |fields: &[&str], value| Mutation::Set {
        path: shape
            .iter()
            .cloned()
            .chain(fields.iter().map(|field| key(field)))
            .collect(),
        value,
    };
    let resize = make_set(&["geometry", "width"], json!(100));
    let relocate = make_set(&["placement", "from", "row"], json!(12));
    assert!(
        mutations::rebase(
            vec![resize.clone()],
            &[changeset(vec![relocate], "a")],
            ("z", "local")
        )
        .is_err()
    );

    let color = make_set(&["style", "color"], json!("#0011FF"));
    assert_eq!(
        mutations::rebase(
            vec![resize.clone()],
            &[changeset(vec![color], "z")],
            ("a", "local")
        )
        .unwrap(),
        vec![resize]
    );

    let ole = |offset, insert: &str| Mutation::Text {
        path: shape
            .iter()
            .cloned()
            .chain([
                key("metadata"),
                key("officeOleAttachment"),
                key("attachmentId"),
            ])
            .collect(),
        offset,
        delete: 1,
        insert: insert.into(),
    };
    assert!(
        mutations::rebase(
            vec![ole(0, "a")],
            &[changeset(vec![ole(5, "c")], "a")],
            ("z", "local")
        )
        .is_err()
    );
    assert!(
        mutations::rebase(
            vec![ole(0, "a")],
            &[changeset(vec![ole(0, "a")], "a")],
            ("z", "local")
        )
        .unwrap()
        .is_empty()
    );
}

#[test]
fn reorder_preserves_concurrent_text_and_style() {
    let base = json!({"id":"doc","kind":"document","page":{},"blocks":[{"id":"a","text":"AB","style":{"bold":false}},{"id":"b","text":"B"}]});
    let path = vec![key("blocks")];
    let result = converge(
        &base,
        &[movement(path.clone(), path, "a", None)],
        &[
            Mutation::Text {
                path: vec![key("blocks"), id("a"), key("text")],
                offset: 1,
                delete: 0,
                insert: "远端".into(),
            },
            Mutation::Set {
                path: vec![key("blocks"), id("a"), key("style"), key("bold")],
                value: json!(true),
            },
        ],
    );
    assert_eq!(result["blocks"][1]["text"], "A远端B");
    assert_eq!(result["blocks"][1]["style"]["bold"], true);
}
#[test]
fn losing_repeated_moves_keep_text_edits_at_the_winning_location() {
    let base = json!({"id":"doc","kind":"document","page":{},"blocks":[],"containers":[{"id":"x","blocks":[{"id":"a","text":"AB"}]},{"id":"y","blocks":[]},{"id":"z","blocks":[]},{"id":"r","blocks":[]}]});
    let result = converge(
        &base,
        &[
            Mutation::Text {
                path: text("x"),
                offset: 0,
                delete: 0,
                insert: "X".into(),
            },
            movement(collection("x"), collection("y"), "a", None),
            Mutation::Text {
                path: text("y"),
                offset: 2,
                delete: 0,
                insert: "Y".into(),
            },
            movement(collection("y"), collection("z"), "a", None),
        ],
        &[
            movement(collection("x"), collection("r"), "a", None),
            Mutation::Text {
                path: text("r"),
                offset: 1,
                delete: 0,
                insert: "R".into(),
            },
        ],
    );
    assert_eq!(result["containers"][3]["blocks"][0]["text"], "XAYRB");
    for index in 0..3 {
        assert_eq!(result["containers"][index]["blocks"], json!([]));
    }
}
#[test]
fn ancestor_deletion_includes_a_child_moved_out_concurrently() {
    let base = json!({"id":"doc","kind":"document","page":{},"blocks":[],"containers":[{"id":"x","blocks":[{"id":"a","text":"A"}]},{"id":"y","blocks":[]}]});
    let result = converge(
        &base,
        &[Mutation::Remove {
            path: vec![key("containers"), id("x")],
            next_id: None,
        }],
        &[movement(collection("x"), collection("y"), "a", None)],
    );
    assert_eq!(result["containers"], json!([{"id":"y","blocks":[]}]));
}
#[test]
fn neighbours_are_prepared_from_the_actual_source_snapshot() {
    let base = json!({"id":"doc","kind":"document","page":{},"blocks":[{"id":"a"},{"id":"b"},{"id":"c"},{"id":"d"}]});
    let result = converge(
        &base,
        &[Mutation::Insert {
            path: vec![key("blocks")],
            before_id: Some("b".into()),
            value: json!({"id":"new"}),
        }],
        &[
            Mutation::Remove {
                path: vec![key("blocks"), id("b")],
                next_id: Some("spoofed".into()),
            },
            Mutation::Remove {
                path: vec![key("blocks"), id("c")],
                next_id: Some("spoofed".into()),
            },
        ],
    );
    assert_eq!(
        result["blocks"],
        json!([{"id":"a"},{"id":"new"},{"id":"d"}])
    );
}
#[test]
fn move_and_insert_at_a_destination_use_transaction_order() {
    let base =
        json!({"id":"doc","kind":"document","page":{},"blocks":[{"id":"a"},{"id":"b"},{"id":"c"}]});
    let result = converge(
        &base,
        &[movement(
            vec![key("blocks")],
            vec![key("blocks")],
            "c",
            Some("a"),
        )],
        &[Mutation::Insert {
            path: vec![key("blocks")],
            before_id: Some("a".into()),
            value: json!({"id":"new"}),
        }],
    );
    assert_eq!(
        result["blocks"],
        json!([{"id":"c"},{"id":"new"},{"id":"a"},{"id":"b"}])
    );
}
#[test]
fn property_winners_use_unicode_scalar_order() {
    let mut base =
        json!({"id":"doc","kind":"document","page":{},"blocks":[{"id":"a","flag":false}]});
    let path = vec![key("blocks"), id("a"), key("flag")];
    let local = Mutation::Set {
        path: path.clone(),
        value: json!(true),
    };
    let remote = Mutation::Set {
        path,
        value: json!(false),
    };
    let changes = mutations::rebase(
        vec![local],
        &[changeset(vec![remote], "\u{e000}")],
        ("\u{10000}", "transaction"),
    )
    .unwrap();
    for change in &changes {
        mutations::apply(&mut base, change).unwrap();
    }
    assert_eq!(base["blocks"][0]["flag"], true);
}

#[test]
fn independent_first_review_marks_keep_each_author_after_bidirectional_replay() {
    let base = json!({"id":"doc","kind":"document","page":{},"blocks":[{"id":"a"},{"id":"b"}],
        "metadata":{"documentRevisions":{"version":1,"tracking":true,"changes":[],"unresolved":[]}}});
    let edits = |author: &str, align: &str| {
        [
            Mutation::Set {
                path: vec![key("blocks"), id(author), key("style")],
                value: json!({"textAlign":align}),
            },
            Mutation::Set {
                path: vec![
                    key("metadata"),
                    key("documentRevisions"),
                    key("paragraphFormats"),
                ],
                value: json!([{"id":format!("review-{author}"),"kind":"formatting","blockId":author,"author":author,"before":{}}]),
            },
        ]
    };
    let result = converge(&base, &edits("a", "left"), &edits("b", "right"));
    assert_eq!(result["blocks"][0]["style"]["textAlign"], "left");
    assert_eq!(result["blocks"][1]["style"]["textAlign"], "right");
    let reviews = &result["metadata"]["documentRevisions"]["paragraphFormats"];
    assert_eq!(reviews[0]["id"], "review-a");
    assert_eq!(reviews[1]["id"], "review-b");
}

#[test]
fn tracked_run_offsets_and_archived_boundaries_are_protected_in_both_replay_directions() {
    let run = |run_id: &str| Mutation::Text {
        path: vec![key("blocks"), id("p"), key("runs"), id(run_id), key("text")],
        offset: 0,
        delete: 0,
        insert: "😀".into(),
    };
    let local = vec![
        run("right"),
        Mutation::Insert {
            path: vec![key("metadata"), key("documentRevisions"), key("changes")],
            before_id: None,
            value: json!({"id":"tracked","blockId":"p","kind":"insertion","startOffset":5,"endOffset":7}),
        },
    ];
    let remote = vec![run("left")];
    let conflict = |left: Vec<Mutation>, right: Vec<Mutation>| {
        assert!(
            mutations::rebase(left, &[changeset(right, "z")], ("a", "transaction")).is_err(),
            "both peers retain their unconfirmed review data"
        );
    };
    conflict(local.clone(), remote.clone());
    conflict(remote, local);
    let archive = |row: &str, next: &str| {
        vec![
            Mutation::Remove {
                path: vec![
                    key("blocks"),
                    id("table"),
                    key("metadata"),
                    key("table"),
                    key("rows"),
                    id(row),
                ],
                next_id: Some(next.into()),
            },
            Mutation::Set {
                path: vec![key("metadata"), key("documentRevisions"), key("tableRows")],
                value: json!([{"id":format!("archive-{row}"),"kind":"deletion","tableId":"table","rowId":row,"beforeRowId":next}]),
            },
        ]
    };
    conflict(archive("first", "second"), archive("second", "third"));
    conflict(archive("second", "third"), archive("first", "second"));
}
