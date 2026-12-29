import type { IInitialForm } from './ICivixSmartFormProps';

let initialForm: IInitialForm | undefined;
let previousAnswers: Record<number, string> = {};

export const setInitialFormRuntime = (form: IInitialForm | undefined): void => { initialForm = form; };
export const getInitialFormRuntime = (): IInitialForm | undefined => initialForm;
export const setPreviousAnswersRuntime = (answers: Record<number, string>): void => {
  previousAnswers = answers;
  window.dispatchEvent(new CustomEvent('civix-previous-answers-changed'));
};
export const getPreviousAnswersRuntime = (): Record<number, string> => previousAnswers;
