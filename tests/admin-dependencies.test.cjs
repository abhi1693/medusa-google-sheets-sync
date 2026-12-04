const assert = require("node:assert/strict")
const { test } = require("node:test")
const { createRequire } = require("node:module")
const { createElement } = require("react")
const { renderToStaticMarkup } = require("react-dom/server")

// Resolve the same dependency tree as the pinned Medusa Dashboard.
const dashboard = createRequire(require.resolve("@medusajs/dashboard"))
const { I18nextProvider, initReactI18next, useTranslation } =
  dashboard("react-i18next")
const { StaticRouter, Link } = dashboard("react-router-dom")

test("Dashboard translations and links render with the locked Admin dependencies", async () => {
  const i18n = dashboard("i18next").createInstance()
  await i18n.use(initReactI18next).init({
    lng: "en",
    fallbackLng: "en",
    resources: { en: { translation: { settings: "Sync settings" } } },
    interpolation: { escapeValue: false },
  })
  function SettingsLink() {
    const { t } = useTranslation()
    return createElement(
      Link,
      { to: "/settings/google-sheets-sync" },
      t("settings")
    )
  }
  const html = renderToStaticMarkup(
    createElement(
      I18nextProvider,
      { i18n },
      createElement(
        StaticRouter,
        { location: "/" },
        createElement(SettingsLink)
      )
    )
  )
  assert.match(html, /href="\/settings\/google-sheets-sync"/)
  assert.match(html, />Sync settings<\/a>/)
})
