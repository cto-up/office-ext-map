import { createApp } from "vue";
import { connect } from "office-ext-sdk";
import {
  defineParts,
  OfficeCursors,
  OfficePeople,
  OfficeToast,
} from "office-ext-sdk/parts";
import { OfficeText } from "office-ext-sdk/parts/text";
import App from "./App.vue";
import "./fonts.css";
import "./map.css";
import "./figures.css";

defineParts(OfficeToast, OfficePeople, OfficeCursors, OfficeText);
void connect().then((app) => {
  document.documentElement.lang = app.context.locale;
  createApp(App, { app }).mount("#app");
});
