use super::common::menu_button;
use super::{WordApp, json};
use craft::behavior::IconId;
use craft::keymap::CommandRef;
use craft::menu::{RibbonGroup, RibbonRow};
use craft::ui::buttons::{Arrangement, Button};
use craft::ui::contract::{Gap, Props as _, Show as _, ShowContainer as _};
use craft::ui::display::Divider;
use craft::ui::layout_components::Stack;
use craft::ui::menu::MenuItem;

/// The two groups «مَتْن» keeps from the References tab, drawn at the end of Insert: a document is
/// written with a table of contents and footnotes; the rest of the tab (Research, Citations &
/// Bibliography, Captions, Index, Table of Authorities) goes with it.
pub(super) fn toc_and_footnotes(row: &mut RibbonRow<'_>, _app: &mut WordApp) {
    row.group(RibbonGroup::new("Table of Contents", crate::tl!("Table of Contents"), IconId::new("toc").into()), |ui| {
        menu_button(
            ui,
            Button::new(crate::tl!("Table of\nContents"))
                .icon(IconId::new("toc"))
                .tooltip(crate::tl!("Table of Contents"))
                .arrangement(Arrangement::Stacked),
            crate::tl!("Table of Contents"),
            Some("references.toc"),
            |ui, _| {
                for (label, params) in [
                    ("Automatic Table 1 (3 levels)", json!({"levels": 3})),
                    ("Automatic Table 2 (2 levels)", json!({"levels": 2, "title": "Table of Contents"})),
                ] {
                    MenuItem::command(CommandRef::with_params("references.toc", params)).label(crate::tl!(label)).show(ui);
                }
                Divider::horizontal().show(ui);
                MenuItem::command(CommandRef::with_params("ui.dialog", json!({"name": "toc"})))
                    .label(crate::tl!("Custom Table of Contents…"))
                    .show(ui);
                MenuItem::command(CommandRef::with_params("references.removeToc", json!({}))).label(crate::tl!("Remove Table of Contents")).show(ui);
            },
        );
        Stack::new().gap(Gap::Tight).show(ui, |ui, _| {
            menu_button(
                ui,
                Button::new(crate::tl!("Add Text")).icon(IconId::new("addText")).tooltip(crate::tl!("Add Text")),
                crate::tl!("Add Text"),
                Some("references.addText"),
                |ui, _| {
                    MenuItem::command(CommandRef::with_params("references.addText", json!({"level": 0})))
                        .label(crate::tl!("Do Not Show in TOC"))
                        .show(ui);
                    for l in 1..=3u64 {
                        let label = format!("Level {l}");
                        MenuItem::command(CommandRef::with_params("references.addText", json!({"level": l})))
                            .label(crate::tl!(&label).to_string())
                            .show(ui);
                    }
                },
            );
            Button::command(CommandRef::with_params("references.updateToc", json!({})))
                .label(crate::tl!("Update Table"))
                .icon(IconId::new("updateTable"))
                .show(ui);
        });
    });
    row.group(RibbonGroup::new("Footnotes", crate::tl!("Footnotes"), crate::icons::spec("footnote")).launcher("references.noteOptions"), |ui| {
        Button::command(CommandRef::with_params("references.footnote", json!({})))
            .label(crate::tl!("Insert\nFootnote"))
            .icon(crate::icons::spec("footnote"))
            .arrangement(Arrangement::Stacked)
            .show(ui);
        Stack::new().gap(Gap::Tight).show(ui, |ui, _| {
            for (key, label, id) in [
                ("endnote", "Insert Endnote", "references.endnote"),
                ("nextFootnote", "Next Footnote", "references.nextFootnote"),
                ("showNotes", "Show Notes", "references.notes"),
            ] {
                Button::command(CommandRef::with_params(id, json!({}))).label(crate::tl!(label)).icon(crate::icons::spec(key)).show(ui);
            }
        });
    });
}

/// Zotero (`docs/zotero.md`): the Zotero desktop app does the work in its own window.
pub(super) fn zotero(row: &mut RibbonRow<'_>, _app: &mut WordApp) {
    let big = |ui: &mut egui::Ui, key: &'static str, label: &'static str, id: &'static str| {
        Button::command(CommandRef::with_params(id, json!({})))
            .label(crate::tl!(label))
            .icon(crate::icons::spec(key))
            .arrangement(Arrangement::Stacked)
            .show(ui);
    };
    row.group(RibbonGroup::new("Provider", crate::tl!("Provider"), crate::icons::spec("citation")), |ui| {
        menu_button(
            ui,
            Button::new(crate::tl!("Provider")).icon(crate::icons::spec("citation")).tooltip(crate::tl!("Citation Provider")),
            crate::tl!("Citation Provider"),
            Some("ui.citations.provider"),
            |ui, _| {
                MenuItem::command(CommandRef::with_params("ui.citations.provider", json!({"value": "zotero"})))
                    .label(crate::tl!("Zotero"))
                    .radio_mark(true)
                    .show(ui);
            },
        );
    });
    row.group(RibbonGroup::new("Citations", crate::tl!("Citations"), crate::icons::spec("citation")), |ui| {
        big(ui, "citation", "Add/Edit\nCitation", "ui.zotero.addEditCitation");
        big(ui, "addNote", "Add\nNote", "ui.zotero.addNote");
        big(ui, "pastCitation", "Move Past\nCitation", "caret.pastCitation");
    });
    row.group(RibbonGroup::new("Bibliography", crate::tl!("Bibliography"), IconId::new("bibliography").into()), |ui| {
        big(ui, "bibliography", "Add/Edit\nBibliography", "ui.zotero.addEditBibliography");
    });
    row.group(RibbonGroup::new("Document", crate::tl!("Document"), IconId::new("docPrefs").into()), |ui| {
        big(ui, "update", "Refresh", "ui.zotero.refresh");
        big(ui, "docPrefs", "Document\nPreferences", "ui.zotero.setDocPrefs");
        big(ui, "unlinkCitations", "Unlink\nCitations", "ui.zotero.removeCodes");
    });
}
