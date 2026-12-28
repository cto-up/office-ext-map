import { createApp } from "vue";
import { connect } from "office-ext-sdk";
import { defineParts, OfficeToast } from "office-ext-sdk/parts";
import App from "./App.vue";
import "./map.css";

defineParts(OfficeToast);
void connect().then((app) => {
  document.documentElement.lang = app.context.locale;
  createApp(App, { app }).mount("#app");
});
