// Minimal Office.js CustomFunctions runtime ambient declarations (hosted by office.js),
// avoiding an extra @types/custom-functions-runtime dependency.
declare namespace CustomFunctions {
  enum ErrorCode {
    divisionByZero = "#DIV/0!",
    invalidName = "#NAME?",
    invalidNumber = "#NUM!",
    invalidReference = "#REF!",
    invalidValue = "#VALUE!",
    notAvailable = "#N/A",
    nullReference = "#NULL!",
  }

  class Error {
    code: ErrorCode;
    message?: string;
    constructor(code: ErrorCode, message?: string);
  }

  function associate(
    id: string,
    functionObject: (...args: never[]) => unknown,
  ): void;
}
