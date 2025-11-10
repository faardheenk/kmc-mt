import {
  BaseApplicationCustomizer,
  PlaceholderContent,
  PlaceholderName,
} from "@microsoft/sp-application-base";
import * as React from "react";
import * as ReactDom from "react-dom";
import Header from "./components/header";

// import Header from "./components/Header";

export default class HeaderApplicationCustomizer extends BaseApplicationCustomizer<{}> {
  private _topPlaceholder: PlaceholderContent | undefined;

  public onInit(): Promise<void> {
    return Promise.resolve();
  }

  private _renderPlaceHolders(): void {
    console.log("HelloWorldApplicationCustomizer._renderPlaceHolders()");
    console.log(
      "Available placeholders: ",
      this.context.placeholderProvider.placeholderNames
        .map((name) => PlaceholderName[name])
        .join(", ")
    );

    // Handling the top placeholder
    if (!this._topPlaceholder) {
      this._topPlaceholder = this.context.placeholderProvider.tryCreateContent(
        PlaceholderName.Top,
        { onDispose: this._onDispose }
      );

      if (this._topPlaceholder?.domElement) {
        // const existingElement = document.getElementById("mainHeader");
        // if (document.body.contains(existingElement)) return;

        const element = React.createElement(Header);
        ReactDom.render(element, this._topPlaceholder.domElement);
      }
    }
  }
  private _onDispose(): void {
    console.log("HelloWorldApplicationCustomizer._onDispose()");
  }
}
