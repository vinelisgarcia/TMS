(function (root, factory) {
  const domain = factory();
  if (typeof module === 'object' && module.exports) module.exports = domain;
  else root.TMSRouteChargeDomain = domain;
})(typeof globalThis !== 'undefined' ? globalThis : this, function () {
  'use strict';

  const supportedCurrencies = new Set(['DOP', 'USD']);
  const scalar = value => typeof value === 'string' ||
    (typeof value === 'number' && Number.isFinite(value));
  const text = value => scalar(value) ? String(value).trim() : '';
  const tag = value => text(value).normalize('NFKC').toUpperCase();
  const absent = value => value == null || (typeof value === 'string' && !value.trim());

  function isoDate(value) {
    const m = /^(\d{4})-(\d{2})-(\d{2})$/.exec(text(value));
    if (!m) return null;
    const year = Number(m[1]), month = Number(m[2]), day = Number(m[3]);
    const leap = year % 4 === 0 && (year % 100 !== 0 || year % 400 === 0);
    const days = [31, leap ? 29 : 28, 31, 30, 31, 30, 31, 31, 30, 31, 30, 31];
    return year > 0 && month >= 1 && month <= 12 && day >= 1 && day <= days[month - 1]
      ? m[0] : null;
  }

  // No locale/currency inference and no floating-point multiplication.
  // DOP and USD both have two minor units.
  function minorUnits(value) {
    const match = /^(\d{1,16})(?:\.(\d{1,2}))?$/.exec(text(value));
    if (!match) return null;
    const cents = BigInt(match[1]) * 100n +
      BigInt((match[2] || '').padEnd(2, '0'));
    return cents <= BigInt(Number.MAX_SAFE_INTEGER) ? Number(cents) : null;
  }

  function tripKey(record) {
    const values = [isoDate(record?.date), tag(record?.route), tag(record?.truck), tag(record?.trip)];
    return values.every(Boolean) ? JSON.stringify(values) : null;
  }

  function rateKey(provider, route, vehicle) {
    const values = [tag(provider), tag(route), tag(vehicle)];
    return values.every(Boolean) ? JSON.stringify(values) : null;
  }

  function add(map, key, value) {
    if (key === null) return;
    if (!map.has(key)) map.set(key, []);
    map.get(key).push(value);
  }

  function audit({trips = [], rates = [], charges = []} = {}) {
    const inputTrips = Array.isArray(trips) ? trips : [];
    const inputRates = Array.isArray(rates) ? rates : [];
    const inputCharges = Array.isArray(charges) ? charges : [];
    const tripsByKey = new Map(), ratesByKey = new Map(), chargesByKey = new Map();

    for (const trip of inputTrips) add(tripsByKey, tripKey(trip), trip);
    for (const rate of inputRates) add(ratesByKey, rateKey(rate?.provider, rate?.route, rate?.vehicle), rate);
    for (const charge of inputCharges) add(chargesByKey, tripKey(charge), charge);

    const unmatchedCharges = inputCharges.filter(charge => tripsByKey.get(tripKey(charge))?.length !== 1);
    const rows = inputTrips.map(trip => {
      const key = tripKey(trip);
      const row = {
        ...trip, provider: text(trip?.provider), vehicle: text(trip?.vehicle), invoice: '',
        currency: '', base: null, approvedSurcharge: null,
        expected: null, billed: null, difference: null
      };
      const finish = status => ({...row, status});
      if (!key || tripsByKey.get(key).length !== 1) return finish('invalid');

      const chargeMatches = chargesByKey.get(key) || [];
      if (chargeMatches.length > 1) return finish('ambiguous_charge');
      const charge = chargeMatches[0];
      const provider = text(charge?.provider), vehicle = text(charge?.vehicle);
      if ((row.provider && provider && tag(row.provider) !== tag(provider)) ||
          (row.vehicle && vehicle && tag(row.vehicle) !== tag(vehicle))) return finish('invalid');
      row.provider ||= provider;
      row.vehicle ||= vehicle;
      row.invoice = text(charge?.invoice);

      const billedCurrency = tag(charge?.currency);
      const hasAmount = !absent(charge?.amount);
      const amount = hasAmount ? minorUnits(charge.amount) : null;
      const approved = absent(charge?.surcharge) ? 0 : minorUnits(charge.surcharge);
      if ((hasAmount && amount === null) || approved === null ||
          (!absent(charge?.invoice) && !row.invoice) ||
          (billedCurrency && !supportedCurrencies.has(billedCurrency)) ||
          (hasAmount && !supportedCurrencies.has(billedCurrency))) return finish('invalid');

      const hasCharge = Boolean(row.invoice && hasAmount);
      if (hasCharge) {
        row.currency = billedCurrency;
        row.billed = amount;
        row.approvedSurcharge = approved;
      }

      const dimensions = rateKey(row.provider, trip.route, row.vehicle);
      if (!dimensions) return finish(hasCharge ? 'missing_rate' : 'missing_charge');

      const date = isoDate(trip.date);
      const active = [];
      for (const rate of ratesByKey.get(dimensions) || []) {
        const from = isoDate(rate.from);
        const open = absent(rate.to);
        const to = open ? null : isoDate(rate.to);
        // A malformed interval on those dimensions might also cover this trip.
        if (!from || (!open && !to) || (to && to < from)) return finish('invalid');
        if (from <= date && (!to || date <= to)) active.push(rate);
      }
      if (active.length > 1) return finish('ambiguous_rate');
      if (active.length === 0) return finish(hasCharge ? 'missing_rate' : 'missing_charge');

      const rate = active[0];
      const rateCurrency = tag(rate.currency);
      const base = minorUnits(rate.base);
      if (!supportedCurrencies.has(rateCurrency) || base === null ||
          !Number.isSafeInteger(base + approved)) return finish('invalid');
      const comparisonCurrency = hasCharge || approved > 0 ? billedCurrency : null;
      if (comparisonCurrency && comparisonCurrency !== rateCurrency) return finish('currency_mismatch');
      // An explicit surcharge cannot be added to a rate in an unspecified currency.
      if (approved > 0 && !supportedCurrencies.has(billedCurrency)) return finish('invalid');

      row.currency = rateCurrency;
      row.base = base;
      row.approvedSurcharge = approved;
      row.expected = base + approved;
      if (!hasCharge) return finish('missing_charge');

      row.difference = row.billed - row.expected;
      return finish(row.difference === 0 ? 'ok' : 'difference');
    });

    return {rows, unmatchedCharges};
  }

  return {audit};
});
