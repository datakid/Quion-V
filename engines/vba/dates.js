import {val, num, str, fault} from './values.js'
const epoch = Date.UTC(1899, 11, 30)
const whole = value => {
  if (!Number.isInteger(value.value)) throw Error('Unsupported date argument')
  return value.value
}
const serial = value => {
  if (typeof value.value !== 'number' || value.value < 61 || value.value > 2958465)
    throw Error('Unsupported date value')
  return value.value
}
const calendar = value => new Date(epoch + Math.floor(serial(value)) * 86400000)
const date = number => val('Date', serial({value: number}))
const onlyDays = value => {
  if (String(value.value).toLowerCase() !== 'd') throw Error('Only the "d" date interval is supported')
}
export const dateFunctions = {
  dateserial([year, month, day]) {
    if (whole(year) < 100 || year.value > 9999) fault(5)
    return date((Date.UTC(year.value, whole(month) - 1, whole(day)) - epoch) / 86400000)
  },
  year: ([value]) => num(calendar(value).getUTCFullYear()),
  month: ([value]) => num(calendar(value).getUTCMonth() + 1),
  day: ([value]) => num(calendar(value).getUTCDate()),
  weekday: ([value]) => num(calendar(value).getUTCDay() + 1),
  dateadd([interval, count, value]) {
    onlyDays(interval)
    return date(serial(value) + whole(count))
  },
  datediff([interval, from, to]) {
    onlyDays(interval)
    return num(Math.floor(serial(to)) - Math.floor(serial(from)))
  }
}
export const dateMasks = ['yyyy-mm-dd', 'yyyy-mm', 'yyyy', 'yyyymm', 'yyyymmdd', 'yyyy_mm_dd', 'dd-mm-yyyy', 'mm-yyyy']
export function formatDate(value, mask) {
  const [year, month, day] = calendar(value).toISOString().slice(0, 10).split('-')
  return str(mask.replace('yyyy', year).replace('mm', month).replace('dd', day))
}
