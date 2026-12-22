# HAMU Excel & Sheets TR-EN

**HAMU · Hüseyin Avni UZUN** | Notepad++ UDL 2.1

[XML indir / Download XML](https://raw.githubusercontent.com/huseyinavniuzun/HAMU-Tools/main/notepad-plus-plus/HAMU-Excel-Sheets-TR-EN.xml) · [English](#english)

## Türkçe

Excel ve Google E-Tablolar formüllerini Notepad++’ta düzenlerken Türkçe ve İngilizce işlev adlarını, sayıları, metinleri ve işleçleri renklendirir. HAMU Tools Excel eklentisini kurmanız gerekmez.

1. Yukarıdaki XML bağlantısını sağ tıklayıp dosyayı **Bağlantıyı farklı kaydet** ile indirin.
2. Notepad++’ta **Dil → Kullanıcı Tanımlı Dil → Dilinizi tanımlayın** penceresini açın. **İçe aktar** ile XML dosyasını seçin.
3. Notepad++’ı yeniden başlatın. **Dil** menüsünden **HAMU Excel & Sheets TR-EN** seçin.

Düz metin formül dosyalarını `.xlfx` veya `.gsfx` uzantısıyla kaydederseniz dil otomatik seçilir. Excel çalışma kitapları için formülü hücrenin formül çubuğundan kopyalayın.

```text
=EĞER(TOPLA(B2:B10)>=100;"Hedefe ulaşıldı";"Devam")
=QUERY(A1:B10;"select A, B where B >= 100";1)
```

Bu tanım formülleri hesaplamaz, doğrulamaz veya çevirmez. İşlevlerin kullanılabilirliği uygulamaya ve sürüme, bağımsız değişken ayırıcıları bölge ayarlarına bağlıdır.

## English

Highlight Turkish and English function names, numbers, strings and operators while editing Excel and Google Sheets formulas in Notepad++. The HAMU Tools Excel add-in is optional.

1. Right-click **Download XML** above and choose **Save link as**.
2. In Notepad++, open **Language → User Defined Language → Define your language**. Click **Import** and select the XML file.
3. Restart Notepad++ and select **HAMU Excel & Sheets TR-EN** from the **Language** menu.

Save plain text formulas as `.xlfx` or `.gsfx` for automatic highlighting. For Excel workbooks, copy the formula from the formula bar.

```text
=IF(SUM(B2:B10)>=100,"Target reached","Keep going")
=QUERY(A1:B10,"select A, B where B >= 100",1)
```

This language definition does not evaluate, validate or translate formulas. Function availability varies by app and version. Argument separators depend on your locale.
