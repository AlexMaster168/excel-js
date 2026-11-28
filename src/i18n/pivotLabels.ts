// Подписи сводной таблицы на текущем языке (итоги, значения, группы дат, фильтр).
import {t} from '@/i18n'
import type {PivotLabels} from '@core/pivot'

export function pivotLabels(): PivotLabels {
  return {
    total: t('pivot.total'),
    grand: t('pivot.grand'),
    blank: t('pivot.blank'),
    values: t('pivot.valuesCaption'),
    caption: (agg, field) => t('pivot.agg.' + agg, {field}),
    unit: (by, field) => t('pivot.unit.' + by, {field}),
    month: m => t('pivot.month.' + m),
    quarter: q => t('pivot.quarter', {q}),
    all: t('pivot.all'),
    multiple: t('pivot.multiple')
  }
}
