import random
import re
from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

W_NS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
W_T_TAG = f'{{{W_NS}}}t'


def change_text_prefix(para, is_question, new_prefix):
    """
    Mətnin əvvəlindəki nömrəni/hərfi silir, şəkil və düsturlara toxunmur.

    Kritik düzəliş: regex-i para.text-ə deyil, XML w:t nodlarının
    birləşmiş mətninə tətbiq edirik. para.text Word-ün daxili node
    bölünməsindən fərqlənə bilər; bu fərq '1800' əvəzinə '800' kimi
    yanlış silintiyə səbəb olurdu.
    """
    # Bütün w:t nodlarını sırayla topla
    t_nodes = list(para._p.iter(W_T_TAG))

    # XML-dəki faktiki birləşmiş mətni al (para.text deyil!)
    xml_text = ''.join(t.text or '' for t in t_nodes)

    if is_question:
        match = re.match(r'^\s*\d+[\.\)]\s*', xml_text)
    else:
        match = re.match(r'^\s*[A-Ea-e][\.\)]\s*', xml_text)

    if match:
        to_remove = len(match.group(0))
        for t in t_nodes:
            if to_remove == 0:
                break
            t_text = t.text or ''
            if not t_text:
                continue
            if len(t_text) <= to_remove:
                to_remove -= len(t_text)
                t.text = ''
            else:
                t.text = t_text[to_remove:]
                to_remove = 0

    new_run = OxmlElement('w:r')
    new_t = OxmlElement('w:t')
    new_t.text = new_prefix
    new_t.set(qn('xml:space'), 'preserve')
    new_run.append(new_t)

    pPr = para._p.find(qn('w:pPr'))
    if pPr is not None:
        pPr.addnext(new_run)
    else:
        para._p.insert(0, new_run)


def parse_document(doc):
    """Sənəddəki sualları və variantları qruplaşdırır."""
    questions = []
    current_q_paras = []
    current_opts = []
    current_opt_paras = []
    state = 'WAIT'

    def save_question():
        if len(current_opts) == 4 and current_opt_paras:
            questions.append({
                'q_paras': list(current_q_paras),
                'opts': current_opts + [current_opt_paras],
                'correct_idx': 0
            })

    for para in doc.paragraphs:
        text = para.text.strip()
        match_opt = re.match(r'^[A-Ea-e][\.\)]\s*', text)
        match_q = re.match(r'^\d+[\.\)]\s*', text)

        if match_q:
            if state == 'O':
                save_question()
            current_q_paras = [para]
            current_opts = []
            current_opt_paras = []
            state = 'Q'
        elif match_opt and state in ('Q', 'O'):
            if state == 'Q':
                state = 'O'
                current_opt_paras = [para]
            else:
                current_opts.append(current_opt_paras)
                current_opt_paras = [para]
        else:
            if state == 'Q':
                current_q_paras.append(para)
            elif state == 'O':
                current_opt_paras.append(para)

    if state == 'O':
        save_question()

    return questions


def select_unique_indices(num_questions, num_variants, per_variant):
    all_indices = list(range(num_questions))

    if num_questions >= num_variants * per_variant:
        shuffled = all_indices[:]
        random.shuffle(shuffled)
        return [shuffled[i * per_variant:(i + 1) * per_variant] for i in range(num_variants)]
    else:
        print(f"⚠️  Xəbərdarlıq: Sual sayı ({num_questions}) tam unikal bölüşdürmə üçün "
              f"kifayət etmir ({num_variants} x {per_variant} = {num_variants * per_variant} lazımdır). "
              f"Suallar variantlar arasında təkrarlana bilər.")
        return [random.sample(all_indices, per_variant) for _ in range(num_variants)]


def hazirla_testleri():
    fayl_adi = 'suallar.docx'
    test_adlari = ['A', 'B', 'C', 'D', 'E']
    opt_letters  = ['A', 'B', 'C', 'D', 'E']
    PER_VARIANT  = 25

    try:
        master_doc = Document(fayl_adi)
        num_questions = len(parse_document(master_doc))
    except Exception as e:
        print(f"Xəta: '{fayl_adi}' faylı tapılmadı və ya açıla bilmədi: {e}")
        return

    print(f"Ümumi tapılan uyğun (5 variantlı) sual sayı: {num_questions}")

    if num_questions < PER_VARIANT:
        print(f"Xəta: Sənəddə kifayət qədər (ən azı {PER_VARIANT}) sual tapılmadı!")
        return

    variant_indices = select_unique_indices(num_questions, len(test_adlari), PER_VARIANT)

    cavab_doc = Document()
    cavab_doc.add_heading('Cavab Açarları', 0)

    for v_idx, hərf in enumerate(test_adlari):
        test_doc = Document(fayl_adi)
        questions = parse_document(test_doc)

        cavab_doc.add_heading(f'{hərf} Açarı', 1)

        body = test_doc._body._body
        original_elements = [p._element for p in test_doc.paragraphs]
        elements_to_keep = set()

        h_para = test_doc.add_paragraph()
        h_run  = h_para.add_run(f'Sınaq İmtahanı - {hərf}')
        h_run.bold = True
        elements_to_keep.add(h_para._element)

        selected = list(variant_indices[v_idx])
        random.shuffle(selected)

        for q_idx, original_q_idx in enumerate(selected, 1):
            q_data = questions[original_q_idx]

            for i, para in enumerate(q_data['q_paras']):
                body.append(para._element)
                elements_to_keep.add(para._element)
                if i == 0:
                    change_text_prefix(para, True, f'{q_idx}. ')

            opt_indices = list(range(5))
            random.shuffle(opt_indices)

            correct_letter = ''
            for new_opt_idx, orig_opt_idx in enumerate(opt_indices):
                yeni_herf = opt_letters[new_opt_idx] + ')'
                for j, para in enumerate(q_data['opts'][orig_opt_idx]):
                    body.append(para._element)
                    elements_to_keep.add(para._element)
                    if j == 0:
                        change_text_prefix(para, False, f'{yeni_herf} ')

                if orig_opt_idx == q_data['correct_idx']:
                    correct_letter = opt_letters[new_opt_idx]

            cavab_doc.add_paragraph(f'{q_idx}. {correct_letter}')

            blank_p = test_doc.add_paragraph('')
            elements_to_keep.add(blank_p._element)

        for el in original_elements:
            if el not in elements_to_keep:
                parent = el.getparent()
                if parent is not None:
                    parent.remove(el)

        test_doc.save(f'Test_{hərf}.docx')
        print(f"✅ Test_{hərf}.docx yaradıldı ({PER_VARIANT} unikal sual).")

    cavab_doc.save('Cavab_Acari.docx')
    print("\n✅ Bütün cavablar 'Cavab_Acari.docx' faylına yazıldı.")


if __name__ == '__main__':
    hazirla_testleri()