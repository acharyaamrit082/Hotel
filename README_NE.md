# होटल कोठा बाँडफाँड

## Excel प्रणाली

1. निर्भरताहरू स्थापना गर्नुहोस्:
   ```bash
   pip install -r requirements.txt
   ```
2. नमूना Excel तयार गर्नुहोस्:
   ```bash
   python room_allocator.py --create-template
   ```
3. `input_data.xlsx` मा `Floors` र `Staff` sheet भर्नुहोस्।
   - `Floors`: Floor, Out, Stay, Eco
   - `Staff`: Name, Floor, Active
   - Home floor नचाहिने Staff को Floor खाली छोड्नुहोस्।
4. बाँडफाँड चलाउनुहोस्:
   ```bash
   python room_allocator.py
   ```
5. नतिजा `output_allocation.xlsx` मा प्राप्त हुन्छ।
