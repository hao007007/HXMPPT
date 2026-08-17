# Bundled vector icon catalog

The skill ships **503 vector icons** that render as native, editable
PowerPoint shapes (freeform geometry) — no font dependency, fill/border/
shadow/opacity all honored, aspect ratio always preserved. Names use
kebab-case; an optional `style:` prefix (`fas:` / `far:` / `mdi:`) is stripped
before lookup, so Font Awesome style names keep working through the alias
map below.

Source: [Material Design Icons](https://pictogrammers.com/library/mdi/)
(Pictogrammers, Apache License 2.0), embedded as path data in
`scripts/icon_catalog.py` at development time — the exporter never touches
the network for icons.

Usage in a `.page` file:

```yaml
- elementType: icon
  bounds: [120, 80, 40, 40]
  iconName: rocket          # or "fas:rocket", "mdi:rocket"
  fill: {type: solid, color: "$primary"}
```

Icon names NOT in this catalog fall back to a legacy Unicode glyph for ~100
common names, and finally to a rounded-rectangle placeholder with a warning.

## Catalog by category

### actions-ui

- `bookmark`
- `bookmark-outline`
- `check`
- `check-circle` (aliases: `circle-check`)
- `check-decagram`
- `close` (aliases: `times`, `xmark`)
- `close-circle`
- `close-octagon`
- `content-copy`
- `content-cut`
- `content-paste`
- `content-save`
- `cursor-default-click`
- `delete` (aliases: `trash`)
- `delete-forever`
- `delete-outline`
- `dots-horizontal`
- `dots-vertical`
- `drag-horizontal`
- `drag-vertical`
- `eye`
- `eye-off`
- `filter`
- `filter-outline`
- `fingerprint`
- `flag`
- `fullscreen`
- `fullscreen-exit`
- `gesture-tap`
- `hand-front-right`
- `key`
- `key-outline`
- `label`
- `loading` (aliases: `spinner`)
- `lock`
- `lock-open`
- `lock-open-outline`
- `lock-outline`
- `magnify` (aliases: `magnifying-glass`, `search`)
- `magnify-minus`
- `magnify-plus`
- `minus`
- `minus-circle`
- `pencil`
- `pencil-outline`
- `pin`
- `pin-off`
- `plus`
- `plus-circle`
- `redo`
- `refresh` (aliases: `rotate`)
- `security`
- `shield`
- `shield-alert`
- `shield-check`
- `sort`
- `sort-alphabetical-ascending`
- `sort-numeric-ascending`
- `sort-variant`
- `sync`
- `tag`
- `undo`

### arrows-navigation

- `arrow-all`
- `arrow-bottom-left`
- `arrow-bottom-right`
- `arrow-collapse`
- `arrow-down`
- `arrow-expand`
- `arrow-left`
- `arrow-right`
- `arrow-split-horizontal`
- `arrow-split-vertical`
- `arrow-top-left`
- `arrow-top-right` (aliases: `arrow-up-right`)
- `arrow-up`
- `arrow-up-down`
- `chevron-double-down`
- `chevron-double-up`
- `chevron-down`
- `chevron-left`
- `chevron-right`
- `chevron-up`
- `compass`
- `compass-off`
- `crosshairs-gps`
- `map`
- `map-marker` (aliases: `location-dot`)
- `map-marker-off`
- `map-outline`
- `menu-down`
- `menu-left`
- `menu-right`
- `menu-up`
- `navigation`
- `navigation-variant`
- `open-in-new`
- `swap-horizontal` (aliases: `arrows-left-right`)
- `swap-vertical`
- `target`
- `transfer-left`
- `transfer-right`

### business-finance

- `account-tie`
- `account-tie-outline`
- `bank`
- `briefcase`
- `briefcase-check`
- `briefcase-outline`
- `calculator`
- `cart`
- `cart-outline`
- `cash`
- `cash-100`
- `cash-multiple`
- `certificate`
- `certificate-outline`
- `chart-arc`
- `chart-areaspline`
- `chart-bar` (aliases: `chart-column`)
- `chart-box`
- `chart-box-outline`
- `chart-bubble`
- `chart-donut`
- `chart-gantt`
- `chart-line`
- `chart-multiple`
- `chart-pie`
- `chart-scatter-plot`
- `chart-timeline`
- `clipboard-text`
- `clipboard-text-outline`
- `credit-card`
- `currency-cny`
- `currency-eur`
- `currency-gbp`
- `currency-jpy` (aliases: `yen-sign`)
- `currency-usd` (aliases: `dollar-sign`)
- `file-document`
- `file-document-outline`
- `file-tree`
- `finance`
- `gavel`
- `handshake` (aliases: `handshake`)
- `handshake-outline`
- `notebook`
- `percent`
- `percent-outline`
- `podium`
- `presentation`
- `projector-screen`
- `receipt`
- `receipt-text-outline`
- `sale`
- `scale-balance`
- `shopping`
- `shopping-outline`
- `signature`
- `store`
- `store-outline`
- `text-box`
- `text-box-outline`
- `trending-down` (aliases: `arrow-trend-down`)
- `trending-neutral`
- `trending-up` (aliases: `arrow-trend-up`)
- `wallet`
- `wallet-outline`

### communication

- `at`
- `attachment`
- `barcode`
- `broadcast`
- `bullhorn`
- `card-account-mail`
- `cloud-download`
- `cloud-upload`
- `comment`
- `comment-outline` (aliases: `comment`)
- `comment-text`
- `comment-text-outline`
- `contacts`
- `download`
- `email` (aliases: `envelope`)
- `email-check`
- `email-outline`
- `export`
- `forum` (aliases: `comments`)
- `import`
- `link`
- `link-off`
- `link-variant`
- `message`
- `message-outline`
- `message-text`
- `message-text-outline`
- `paperclip`
- `phone`
- `phone-hangup`
- `phone-outline`
- `qrcode`
- `send` (aliases: `paper-plane`)
- `share`
- `share-variant`
- `upload`

### education-science

- `account-school`
- `animation`
- `book-alphabet`
- `brain`
- `flask-round-bottom`
- `head-lightbulb`
- `headphones`
- `lightning-bolt-circle`
- `math-compass`
- `pencil-box-multiple`
- `periodic-table`
- `sigma`

### growth-achievement

- `arm-flex`
- `bolt`
- `crown`
- `diamond-stone`
- `fire`
- `flash` (aliases: `bolt`, `lightning`)
- `heart`
- `heart-outline`
- `lightbulb`
- `lightbulb-on`
- `lightbulb-outline`
- `lightning-bolt`
- `medal` (aliases: `award`)
- `rocket`
- `rocket-launch`
- `rocket-outline`
- `seat`
- `star`
- `star-four-points` (aliases: `star-of-life`)
- `star-half-full`
- `star-outline`
- `thumb-down`
- `thumb-up`
- `trophy`
- `trophy-award`
- `trophy-outline` (aliases: `trophy`)

### health-medical

- `heart-pulse`
- `hospital-box`
- `hospital-box-outline`
- `medical-bag`
- `pill`
- `stethoscope`

### home-life

- `baby-face`
- `cat`
- `coffee`
- `coffee-outline`
- `dog`
- `emoticon-happy`
- `food`
- `food-apple`
- `gift`
- `gift-outline`
- `home` (aliases: `house`)
- `home-analytics`
- `home-city`
- `home-outline`
- `lamp`
- `silverware-fork-knife`
- `sofa`
- `wallet-giftcard`

### industry-tools

- `atom`
- `barrel`
- `cog` (aliases: `gear`)
- `cogs`
- `cube-outline`
- `cube-unfolded`
- `dna`
- `factory`
- `flask-empty` (aliases: `flask`)
- `flask-empty-outline`
- `forklift`
- `hammer`
- `hard-hat`
- `math-integral`
- `microscope`
- `molecule`
- `package-variant`
- `package-variant-closed`
- `pencil-ruler`
- `ruler`
- `test-tube`
- `tools`
- `wrench`
- `wrench-outline`

### media-files

- `book-open` (aliases: `book`)
- `book-open-outline`
- `book-open-page-variant`
- `camera`
- `camera-outline`
- `fast-forward`
- `file`
- `file-cad-box`
- `file-excel-box`
- `file-image-outline`
- `file-outline` (aliases: `file`)
- `file-pdf-box`
- `file-powerpoint-box`
- `file-word-box`
- `folder`
- `folder-file-outline`
- `folder-open`
- `folder-outline` (aliases: `folder`)
- `folder-zip`
- `image`
- `image-multiple`
- `image-outline`
- `library`
- `microphone`
- `microphone-outline`
- `movie`
- `movie-outline`
- `music`
- `music-note`
- `note-text`
- `note-text-outline`
- `pause`
- `play`
- `playlist-music`
- `record`
- `record-circle`
- `rewind`
- `script-text`
- `script-text-outline`
- `skip-next`
- `skip-previous`
- `stop`
- `tune`
- `video`
- `video-outline`
- `volume-high`
- `volume-off`

### nature-weather

- `earth` (aliases: `globe`)
- `earth-box`
- `flower`
- `leaf`
- `leaf-off`
- `pine-tree` (aliases: `tree`)
- `recycle`
- `seed`
- `sprout`
- `sun-thermometer`
- `thermometer`
- `tree`
- `water` (aliases: `droplet`)
- `waves`
- `weather-cloudy`
- `weather-fog`
- `weather-lightning`
- `weather-night` (aliases: `moon`)
- `weather-rainy`
- `weather-snowy`
- `weather-sunny` (aliases: `sun`)

### people-organization

- `account` (aliases: `user`)
- `account-cancel`
- `account-card`
- `account-check`
- `account-circle`
- `account-details`
- `account-edit`
- `account-group` (aliases: `users`)
- `account-group-outline`
- `account-minus`
- `account-multiple`
- `account-multiple-outline`
- `account-outline`
- `account-plus`
- `face-man`
- `face-woman`
- `human-male-female`
- `school`
- `school-outline`
- `shield-account`
- `shield-account-outline`

### security-legal

- `account-key`
- `account-lock`
- `lock-question`
- `lock-reset`
- `police-badge`
- `shield-lock`
- `shield-remove`

### status-notifications

- `alarm`
- `alert` (aliases: `triangle-exclamation`, `warning`)
- `alert-circle`
- `alert-octagon`
- `alert-outline`
- `bell`
- `bell-off`
- `bell-outline`
- `bell-ring`
- `check-circle-outline`
- `close-circle-outline`
- `comment-alert`
- `emoticon`
- `emoticon-outline`
- `exclamation`
- `help-circle` (aliases: `question`)
- `help-circle-outline`
- `information` (aliases: `circle-info`, `info`)
- `information-outline`
- `minus-circle-outline`

### tech-development

- `api`
- `bluetooth`
- `bug`
- `cellphone`
- `chip`
- `cloud`
- `cloud-alert`
- `cloud-check`
- `cloud-off-outline`
- `cloud-outline`
- `code-braces`
- `code-json`
- `code-tags`
- `console`
- `console-line`
- `database`
- `database-outline`
- `git`
- `github`
- `gradient-vertical`
- `harddisk`
- `incognito`
- `keyboard`
- `language-css3`
- `language-go`
- `language-html5`
- `language-java`
- `language-javascript`
- `language-python`
- `language-swift`
- `language-typescript`
- `laptop`
- `lock-pattern`
- `memory`
- `monitor`
- `mouse`
- `printer`
- `robot`
- `robot-outline`
- `server`
- `server-network`
- `source-branch`
- `source-merge`
- `tablet`
- `tune-vertical`
- `usb`
- `vector-curve`
- `web`
- `web-box`
- `wifi`
- `wifi-off`
- `xml`

### time-calendar

- `calendar`
- `calendar-blank`
- `calendar-check`
- `calendar-clock`
- `calendar-month`
- `calendar-range`
- `calendar-text`
- `calendar-today`
- `calendar-week`
- `clock`
- `clock-alert`
- `clock-outline` (aliases: `clock`)
- `history`
- `timer`
- `timer-outline`
- `update`

### transport-travel

- `airplane`
- `airplane-takeoff`
- `beach`
- `bike`
- `car`
- `car-convertible`
- `car-outline`
- `ferry`
- `map-marker-radius`
- `map-search`
- `road`
- `ship-wheel`
- `train-car`
- `walk`
