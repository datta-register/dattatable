[![Current Version](https://badge.fury.io/js/dattatable.svg)](https://www.npmjs.com/package/dattatable) [![Downloads](https://img.shields.io/npm/dm/dattatable.svg)](https://www.npmjs.com/package/dattatable) [![Total Downloads](https://img.shields.io/npm/dt/dattatable.svg)](https://www.npmjs.com/package/dattatable)

# DattaTable Library

This library will help generate a dashboard or an interactive [datatables.net](https://datatables.net/) table referencing data from a SharePoint list.

## Supported Environments

* SharePoint On-Premise Environments 2013+
* SharePoint Online (Classic/Modern)

## How to Use

Follow this [code walkthrough](https://github.com/gunjandatta/sp-dashboard/wiki) to build a basic example of this solution.

## [Documentation](https://datta-register.github.io/dattatable/)

### Common Methods

* [formatDateTimeValue](https://datta-register.github.io/dattatable/modules.html#formatDateTimeValue)
* [formatDateValue](https://datta-register.github.io/dattatable/modules.html#formatDateValue)

### Components

* [Canvas Form](https://datta-register.github.io/dattatable/classes/CanvasForm.html)
* [Dashboard](https://datta-register.github.io/dattatable/classes/Dashboard.html)
* [Installation Required](https://datta-register.github.io/dattatable/classes/InstallationRequired.html)
* [Item Form](https://datta-register.github.io/dattatable/classes/ItemForm.html)
* [Loading Dialog](https://datta-register.github.io/dattatable/classes/LoadingDialog.html)
* [Modal](https://datta-register.github.io/dattatable/classes/Modal.html)

### Dashboard Components

* [DataTable](https://datta-register.github.io/dattatable/classes/DataTable.html)
* [FilterSlideout](https://datta-register.github.io/dattatable/classes/FilterSlideout.html)
* [Footer](https://datta-register.github.io/dattatable/classes/Footer.html)
* [Header](https://datta-register.github.io/dattatable/classes/Header.html)
* [Navigation](https://datta-register.github.io/dattatable/classes/Navigation.html)

### Tile Templates

Choose a built-in tile style with `tiles.template`. The default style is unchanged
when the property is omitted. Available presets are `modern`, `soft`, `accent`,
and `compact`.

```ts
new Dashboard({
    el,
    tiles: {
        template: "modern",
        items
    }
});
```

### Dashboard Template

Choose a dashboard preset based on the experience you want. Each applies the
professional navigation, spacing, typography, responsive layout, and modern tile
base while preserving your existing card content, icon, and rendering callbacks.

* `professional` — neutral polished dashboard.
* `service-health` — status-first service cards with room for service icons.
* `message-center` — metadata header, long-form content, and action footer.
* `license-manager` — organization tiles with primary accents and badge-friendly footers.

An explicit `tiles.template` still overrides the default modern tile appearance.

```ts
new Dashboard({
    el,
    template: "message-center",
    navigation: {
        title: "Message Center",
        items: actions
    },
    tiles: {
        items,
        titleFields: ["Title"],
        bodyFields: ["Summary"]
    }
});
```
