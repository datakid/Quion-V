import {actionsRules} from './rules/actions.js'
import {declarationsRules} from './rules/declarations.js'
import {callsRules} from './rules/calls.js'
import {flowRules} from './rules/flow.js'
import {dataRules} from './rules/data.js'
export function statementRules(context) {
  return [
    ...actionsRules(context),
    ...declarationsRules(context),
    ...callsRules(context),
    ...flowRules(context),
    ...dataRules(context)
  ]
}
