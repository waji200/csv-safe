export { decode, delimiterOf, parse } from './csv.js'
export { harm, harms, isNumber, numberColumns } from './excel.js'
export { letters, toXlsx } from './xlsx.js'

/** One line for each kind of damage. */
export const KINDS = {
  zeros: 'lose the zeros in front',
  digits: 'lose digits at the end. Excel keeps 15 and fills up with zeros',
  date: 'turn into a date',
  exponent: 'turn into another number',
  plus: 'lose the plus sign',
  formula: 'run as a formula',
  long: 'show up like 1.23457E+11, though nothing is lost',
}
