import {BLANK_TRIP_TEMPLATES} from '../constants/carriers';

export function createBlankTrip(forwarderFilter = 'ALL') {
  const template =
    BLANK_TRIP_TEMPLATES[forwarderFilter] ||
    BLANK_TRIP_TEMPLATES['Nippon Express'];
  return {
    ...template,
    id: 'blank-preview',
    isBlank: true,
    dateStr: '',
    timeStr: '',
    sheetTab: '',
    plate: '',
    driver: '',
    phone: '',
    seal: '',
    driverId: '',
    forwarderAddress: '',
    forwarderPic: '',
    forwarderPhone: '',
    delivererPic: '',
    delivererPhone: '',
    commodityLabel: '',
    unitLabel: '',
    metricKey: 'plts',
    metricLabel: 'Pallet',
    totalPalletExpected: 0,
    sourceTotalAvailable: false,
    rows: Array.from({length: 12}, (_, index) => ({
      no: index + 1,
      dnn: '',
      plts: '',
      box: '',
      loose: '',
      gps: '',
      inv: '',
      ticket: '',
      pn: '',
      qty: '',
      cdsNo: '',
      item: '',
      trackingNo: '',
      truckNo: '',
    })),
  };
}
