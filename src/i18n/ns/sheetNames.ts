/**
 * Why a sheet name is refused (`validateSheetName`). Keys are the problem
 * codes of `sheetNameProblem` (`src/utils/sheet-names.ts`).
 */

/** Messages of the sheet name rules, one per problem code. */
export interface SheetNamesStrings {
  /** Nothing but spaces, or nothing at all */
  empty: string;
  /** A space at the start or the end */
  edgeSpace: string;
  /** `{max}`: the longest name allowed (31) */
  tooLong: string;
  /** One of `: \ / ? * [ ]` */
  invalidCharacters: string;
  /** An apostrophe at the start or the end */
  edgeApostrophe: string;
  /** `{name}`: the name asked for, which another sheet has (ignoring case) */
  duplicate: string;
}

export const sheetNamesEn: SheetNamesStrings = {
  empty: 'A sheet name cannot be empty',
  edgeSpace: 'A sheet name cannot start or end with a space',
  tooLong: 'A sheet name cannot be longer than {max} characters',
  invalidCharacters: 'A sheet name cannot contain : \\ / ? * [ or ]',
  edgeApostrophe: 'A sheet name cannot start or end with an apostrophe',
  duplicate: 'There is already a sheet named "{name}"',
};

export const sheetNamesTr: SheetNamesStrings = {
  empty: 'Sayfa adı boş olamaz',
  edgeSpace: 'Sayfa adı boşlukla başlayamaz veya bitemez',
  tooLong: 'Sayfa adı {max} karakterden uzun olamaz',
  invalidCharacters: 'Sayfa adı : \\ / ? * [ veya ] karakterlerini içeremez',
  edgeApostrophe: 'Sayfa adı kesme işaretiyle başlayamaz veya bitemez',
  duplicate: '"{name}" adlı bir sayfa zaten var',
};
