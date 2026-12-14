import { initializeLanguage, localizeDocument } from "../i18n";
void initializeLanguage().then(() => { localizeDocument();return import(/* webpackMode: "eager" */ "./sticky-manager"); });
