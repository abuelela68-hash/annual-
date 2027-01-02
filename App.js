import React, { useEffect, useState } from 'react';
import { Alert, BackHandler, FlatList, Modal, Pressable, StatusBar, StyleSheet, Text, TextInput, View } from 'react-native';
import AsyncStorage from '@react-native-async-storage/async-storage';
import * as Picker from 'expo-document-picker';
import * as FS from 'expo-file-system';
import * as Sharing from 'expo-sharing';
import { CameraView, useCameraPermissions } from 'expo-camera';
import * as XLSX from 'xlsx';

const keyOf = (i) => `${i.code || i.name}|${i.batch}`.toLowerCase();
const clean = (v) => String(v ?? '').trim();
const now = () => new Date().toLocaleString('en-GB');
const place = (e) => [e.location, e.sublocation].filter(Boolean).join(' › ');

// Reads the batch (AI 10) from a GS1 pack code; otherwise returns the raw text
function batchFrom(data) {
  let s = data.replace(/^\]d2/, '').replace(/^\u001d/, '');
  const fixed = { '01': 14, '17': 6, '11': 6 };
  while (s.length > 2) {
    const ai = s.slice(0, 2);
    if (fixed[ai]) { s = s.slice(2 + fixed[ai]); continue; }
    const end = s.indexOf('\u001d');
    const value = s.slice(2, end < 0 ? undefined : end);
    if (ai === '10') return value;
    if (ai !== '21' || end < 0) break;
    s = s.slice(end + 1);
  }
  return data;
}

const Btn = ({ title, onPress, alt }) => (
  <Pressable onPress={onPress} style={[st.btn, alt && st.alt]}>
    <Text style={[st.btnText, alt && st.altText]}>{title}</Text>
  </Pressable>
);

export default function App() {
  const [data, setData] = useState(null);
  const [q, setQ] = useState('');
  const [item, setItem] = useState(null);
  const [qty, setQty] = useState({ big: '', small: '' });
  const [field, setField] = useState('big');
  const [screen, setScreen] = useState('search');
  const [scan, setScan] = useState(false);
  const [draft, setDraft] = useState({});
  const [note, setNote] = useState('');
  const [perm, askPerm] = useCameraPermissions();

  useEffect(() => {
    AsyncStorage.getItem('jard')
      .then((v) => setData(v ? JSON.parse(v) : { items: [], entries: [], location: '', counter: '' }))
      .catch(() => Alert.alert('Could not read saved data', 'Close the app and open it again.'));
  }, []);

  useEffect(() => {
    const sub = BackHandler.addEventListener('hardwareBackPress', () => {
      if (screen === 'search') return false;
      setScreen('search');
      return true;
    });
    return () => sub.remove();
  }, [screen]);

  if (!data) return null;

  const save = (patch) => {
    const next = { ...data, ...patch };
    setData(next);
    AsyncStorage.setItem('jard', JSON.stringify(next)).catch(() => Alert.alert('Not saved', 'Export your counts now.'));
  };
  const live = data.entries.filter((e) => !e.cancelled);
  const totalOf = (i) => live.filter((e) => keyOf(e) === keyOf(i)).reduce((s, e) => s + e.total, 0);

  const open = (i) => { setItem(i); setQty({ big: '', small: '' }); setField('big'); setNote(''); setScreen('qty'); };

  const importItems = async () => {
    try {
      const res = await Picker.getDocumentAsync({ copyToCacheDirectory: true });
      if (res.canceled) return;
      const b64 = await FS.readAsStringAsync(res.assets[0].uri, { encoding: 'base64' });
      const wb = XLSX.read(b64, { type: 'base64', raw: true });
      const rows = XLSX.utils.sheet_to_json(wb.Sheets[wb.SheetNames[0]], { raw: false, defval: '' });
      const items = rows.map((r) => ({
        name: clean(r.name), code: clean(r.code), batch: clean(r.batch), expiry: clean(r.expiry),
        per: Number(r.per_carton) || 1,
        balance: clean(r.balance) === '' ? null : Number(clean(r.balance).replace(/,/g, '')),
      })).filter((i) => i.name);
      if (!items.length) return Alert.alert('No items found', 'The first row must have: name, code, batch, expiry, per_carton, balance');
      save({ items });
      Alert.alert(`${items.length} items imported`);
    } catch (e) { Alert.alert('Import failed', String(e.message)); }
  };

  const exportReport = async () => {
    try {
      const detail = data.entries.map((e) => ({
        Item: e.name, Code: e.code, Batch: e.batch, Expiry: e.expiry, Location: e.location, Sub_location: e.sublocation || '', Notes: e.note || '', Counter: e.counter,
        Cartons: e.big, Packs: e.small, Per_carton: e.per, Total_packs: e.total, Time: e.time,
        Status: e.cancelled ? 'Cancelled' : e.isNew ? 'New item - review' : 'OK',
      }));
      const all = new Map([...data.items, ...live].map((i) => [keyOf(i), i]));
      const summary = [...all.values()].map((i) => {
        const counted = live.some((e) => keyOf(e) === keyOf(i));
        const bal = data.items.find((x) => keyOf(x) === keyOf(i))?.balance;
        return { Item: i.name, Code: i.code, Batch: i.batch, Expiry: i.expiry,
          Counted_packs: counted ? totalOf(i) : 'Not counted', Balance: bal ?? '',
          Difference: counted && bal != null ? totalOf(i) - bal : '' };
      });
      const wb = XLSX.utils.book_new();
      XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(summary), 'Summary');
      XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(detail), 'Detail');
      const uri = FS.cacheDirectory + `jard-${Date.now()}.xlsx`;
      await FS.writeAsStringAsync(uri, XLSX.write(wb, { type: 'base64', bookType: 'xlsx' }), { encoding: 'base64' });
      await Sharing.shareAsync(uri);
    } catch (e) { Alert.alert('Export failed', String(e.message)); }
  };

  const record = (replace) => {
    const big = Number(qty.big || 0), small = Number(qty.small || 0);
    const old = replace
      ? data.entries.map((e) => keyOf(e) === keyOf(item) && place(e) === place(data) ? { ...e, cancelled: true } : e)
      : data.entries;
    const { balance, ...info } = item;
    save({ entries: [...old, { ...info, id: Date.now(), big, small, total: big * item.per + small,
      location: data.location, sublocation: data.sublocation || '', note: clean(note), counter: data.counter, time: now() }] });
    setQ(''); setScreen('search');
  };

  const submit = () => {
    if (qty.big === '' && qty.small === '') return Alert.alert('Enter a quantity (0 is allowed)');
    if (!live.some((e) => keyOf(e) === keyOf(item) && place(e) === place(data))) return record(false);
    Alert.alert('Already counted here', 'Is this an extra quantity or a correction?', [
      { text: 'Back' },
      { text: 'Correction', onPress: () => record(true) },
      { text: 'Extra', onPress: () => record(false) },
    ]);
  };

  const press = (k) => setQty((v) => ({ ...v, [field]: k === '⌫' ? v[field].slice(0, -1) : (v[field] + k).slice(0, 6) }));

  const input = (label, value, onChange, extra) => (
    <TextInput style={st.input} placeholder={label} placeholderTextColor="#6b7c78" value={value} onChangeText={onChange} {...extra} />
  );

  const startScan = async () => {
    const p = perm?.granted ? perm : await askPerm();
    if (p.granted) setScan(true);
    else Alert.alert('Camera not allowed', 'Allow it in the phone settings.');
  };

  const addNew = () => {
    if (!clean(draft.name) || !clean(draft.batch)) return Alert.alert('Name and batch are required');
    const i = { name: clean(draft.name), code: '', batch: clean(draft.batch), expiry: clean(draft.expiry),
      per: Number(draft.per) || 1, balance: null, isNew: true };
    save({ items: [...data.items, i] });
    open(i);
  };

  const words = q.toLowerCase().split(/\s+/).filter(Boolean);
  const found = words.length
    ? data.items.filter((i) => words.every((w) => `${i.name} ${i.code} ${i.batch}`.toLowerCase().includes(w))).slice(0, 40)
    : [];

  return (
    <View style={st.page}>
      <StatusBar barStyle="dark-content" backgroundColor="#eef3f1" />
      {screen === 'search' && (<>
        <View style={st.row}>
          {input('Location', data.location, (location) => save({ location }))}
          {input('Sub-location', data.sublocation || '', (sublocation) => save({ sublocation }))}
        </View>
        <View style={st.row}>{input('Counter name', data.counter, (counter) => save({ counter }))}</View>
        {input('Item name or batch (keyboard mic for voice)', q, setQ, { autoCorrect: false })}
        <Btn title="Scan pack code" onPress={startScan} />
        <FlatList style={{ flex: 1 }} data={found} keyExtractor={(i, n) => keyOf(i) + n} keyboardShouldPersistTaps="handled"
          ListEmptyComponent={<Text style={st.muted}>{!data.items.length ? 'Import your item list to start.' : q ? 'No match.' : `${data.items.length} items ready.`}</Text>}
          renderItem={({ item: i }) => (
            <Pressable style={st.card} onPress={() => data.location && data.counter ? open(i) : Alert.alert('Enter location and counter name first')}>
              <Text style={st.name}>{i.name}</Text>
              <Text style={st.muted}>Batch {i.batch}, expiry {i.expiry || 'not set'}</Text>
            </Pressable>
          )} />
        <View style={st.row}>
          <Btn alt title="Import" onPress={importItems} />
          <Btn alt title="New item" onPress={() => { if (!data.location || !data.counter) return Alert.alert('Enter location and counter name first'); setDraft({ batch: q }); setScreen('new'); }} />
          <Btn alt title="Movements" onPress={() => setScreen('log')} />
          <Btn alt title="Export" onPress={exportReport} />
        </View>
      </>)}

      {screen === 'qty' && (<>
        <Text style={st.title}>{item.name}</Text>
        <Text style={st.muted}>Batch {item.batch}, expiry {item.expiry || 'not set'}, {item.per} packs per carton</Text>
        <Text style={st.muted}>{place(data)}. Counted before: {totalOf(item)} packs</Text>
        <View style={st.row}>
          {['big', 'small'].map((f) => (
            <Pressable key={f} onPress={() => setField(f)} style={[st.qty, field === f && st.active]}>
              <Text style={st.qtyLabel}>{f === 'big' ? 'Cartons' : 'Packs'}</Text>
              <Text style={st.num}>{qty[f] || '0'}</Text>
            </Pressable>
          ))}
        </View>
        <Text style={st.title}>Total: {Number(qty.big) * item.per + Number(qty.small)} packs</Text>
        <View style={st.row}>{input('Notes (optional)', note, setNote)}</View>
        <Text style={st.muted}>{now()}, added automatically</Text>
        <View style={st.pad}>
          {['1', '2', '3', '4', '5', '6', '7', '8', '9', '⌫', '0', 'Next'].map((k) => (
            <Pressable key={k} style={st.key} onPress={() => k === 'Next' ? setField(field === 'big' ? 'small' : 'big') : press(k)}>
              <Text style={st.keyText}>{k}</Text>
            </Pressable>
          ))}
        </View>
        <View style={st.row}><Btn alt title="Back" onPress={() => setScreen('search')} /><Btn title="Save" onPress={submit} /></View>
      </>)}

      {screen === 'new' && (<>
        <Text style={st.title}>New item</Text>
        {[['name', 'Item name'], ['batch', 'Batch number'], ['expiry', 'Expiry (MM/YYYY)'], ['per', 'Packs per carton']].map(([k, label]) => (
          <View key={k}>{input(label, draft[k] || '', (v) => setDraft({ ...draft, [k]: v }))}</View>
        ))}
        <Btn title="Add and count" onPress={addNew} />
        <Btn alt title="Back" onPress={() => setScreen('search')} />
      </>)}

      {screen === 'log' && (<>
        <Text style={st.muted}>Press and hold an entry to cancel it.</Text>
        <FlatList style={{ flex: 1 }} data={[...live].reverse()} keyExtractor={(e) => String(e.id)}
          renderItem={({ item: e }) => (
            <Pressable style={st.card} onLongPress={() => Alert.alert('Cancel this entry?', e.name, [
              { text: 'Keep' },
              { text: 'Cancel entry', onPress: () => save({ entries: data.entries.map((x) => x.id === e.id ? { ...x, cancelled: true } : x) }) },
            ])}>
              <Text style={st.name}>{e.name}, batch {e.batch}</Text>
              <Text style={st.muted}>{e.big} cartons + {e.small} packs = {e.total}, {e.counter}</Text>
              <Text style={st.muted}>{place(e)}, {e.time}</Text>
              {!!e.note && <Text style={st.muted}>Note: {e.note}</Text>}
            </Pressable>
          )} />
        <Btn alt title="Back" onPress={() => setScreen('search')} />
      </>)}

      <Modal visible={scan} onRequestClose={() => setScan(false)}>
        <CameraView style={{ flex: 1 }} barcodeScannerSettings={{ barcodeTypes: ['datamatrix', 'qr', 'code128', 'ean13'] }}
          onBarcodeScanned={scan ? ({ data: d }) => { setScan(false); setQ(batchFrom(d)); } : undefined} />
        <Btn title="Close camera" onPress={() => setScan(false)} />
      </Modal>
    </View>
  );
}

const st = StyleSheet.create({
  page: { flex: 1, backgroundColor: '#eef3f1', padding: 12, paddingTop: (StatusBar.currentHeight || 24) + 8, gap: 8 },
  row: { flexDirection: 'row', gap: 8 },
  input: { flexGrow: 1, flexShrink: 1, backgroundColor: '#fff', borderWidth: 1, borderColor: '#bccbc7', borderRadius: 6, padding: 10, fontSize: 16, color: '#10302a' },
  btn: { flexGrow: 1, backgroundColor: '#0b6b57', padding: 12, borderRadius: 6, alignItems: 'center' },
  alt: { backgroundColor: '#fff', borderWidth: 1, borderColor: '#0b6b57' },
  btnText: { color: '#fff', fontWeight: '600' },
  altText: { color: '#0b6b57' },
  card: { backgroundColor: '#fff', padding: 12, borderBottomWidth: 1, borderColor: '#d5e0dd' },
  name: { fontSize: 17, fontWeight: '600', color: '#10302a' },
  title: { fontSize: 22, fontWeight: '700', color: '#10302a' },
  muted: { color: '#52655f' },
  qty: { flex: 1, backgroundColor: '#fff', borderWidth: 2, borderColor: '#d5e0dd', borderRadius: 8, alignItems: 'center', padding: 8 },
  active: { borderColor: '#0b6b57', backgroundColor: '#dff1ea' },
  qtyLabel: { fontSize: 28, color: '#52655f' },
  num: { fontSize: 28, fontWeight: '700', color: '#10302a' },
  pad: { flex: 1, flexDirection: 'row', flexWrap: 'wrap', justifyContent: 'space-between', alignContent: 'space-between' },
  key: { width: '32%', height: '23%', backgroundColor: '#fff', borderRadius: 8, alignItems: 'center', justifyContent: 'center' },
  keyText: { fontSize: 26, color: '#10302a' },
});
