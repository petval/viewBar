declare interface IViewBarApplicationCustomizerStrings {
  ViewBarAriaLabel: string;
  HiddenViewTooltip: string;
  CountLoadingAriaLabel: string;
  CountErrorTooltip: string;
  ItemsCountAriaLabel: string;
  ItemsCountCappedAriaLabel: string;
}

declare module 'ViewBarApplicationCustomizerStrings' {
  const strings: IViewBarApplicationCustomizerStrings;
  export = strings;
}
