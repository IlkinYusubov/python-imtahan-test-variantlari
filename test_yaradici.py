import random
import re
import copy
from docx import Document

def kopyala_ve_deyis(source_para, doc, is_question=False, q_num=None, is_option=False, new_letter=None):
    """Paraqrafı formatı (düstur, şəkil, qalınlıq) ilə birlikdə kopyalayır və köhnə nömrəni mütləq silir."""
    p_new = doc.add_paragraph()
    p_new._p.clear_content() # Boş yaranmış elementi təmizləyirik
    
    # Bütün XML elementlərini orijinaldan yeni paraqrafa kopyalayırıq
    for child in source_para._p:
        p_new._p.append(copy.deepcopy(child))
        
    # Əgər bu sualın ilk abzasıdırsa (yəni nömrələmə buradadırsa)
    if is_question and q_num is not None:
        full_text = p_new.text
        # Köhnə nömrəni (məsələn: "172.", "5 )", " 10.") tam dəqiqliklə tapırıq
        match = re.match(r'^\s*\d+[\.\)]\s*', full_text)
        if match:
            prefix_len = len(match.group(0))
            chars_to_remove = prefix_len
            
            # Word-ün gizli bloklarından (run) köhnə nömrəyə aid hissələri kəsib atırıq
            for run in p_new.runs:
                if chars_to_remove == 0:
                    break
                run_len = len(run.text)
                if run_len <= chars_to_remove:
                    run.text = ""
                    chars_to_remove -= run_len
                else:
                    run.text = run.text[chars_to_remove:]
                    chars_to_remove = 0
        
        # Sətrin əvvəlinə mütləq olaraq 1-dən 25-ə qədər yeni nömrəmizi qoyuruq
        if p_new.runs:
            p_new.runs[0].text = f"{q_num}. " + p_new.runs[0].text
            
    # Əgər bu variantdırsa, eyni məntiqlə köhnə hərfi silib yenisini qoyuruq
    elif is_option and new_letter is not None:
        full_text = p_new.text
        match = re.match(r'^\s*[A-Ea-e][\.\)]\s*', full_text)
        if match:
            prefix_len = len(match.group(0))
            chars_to_remove = prefix_len
            
            for run in p_new.runs:
                if chars_to_remove == 0:
                    break
                run_len = len(run.text)
                if run_len <= chars_to_remove:
                    run.text = ""
                    chars_to_remove -= run_len
                else:
                    run.text = run.text[chars_to_remove:]
                    chars_to_remove = 0
        
        if p_new.runs:
            p_new.runs[0].text = f"{new_letter} " + p_new.runs[0].text

    return p_new

def hazirla_testleri():
    fayl_adi = "suallar.docx"
    
    try:
        doc = Document(fayl_adi)
    except Exception as e:
        print(f"Xəta: '{fayl_adi}' faylı tapılmadı. Lütfən faylın adını yoxlayın.")
        return

    valid_questions = []
    current_q_paras = []
    current_opts_paras = []

    # Sualları və variantları ayıran alqoritm
    for para in doc.paragraphs:
        text = para.text.strip()
        if not text:
            continue
            
        if re.match(r'^[A-Ea-e][\.\)]\s*', text):
            current_opts_paras.append(para)
        else:
            if current_q_paras and len(current_opts_paras) == 5:
                valid_questions.append({
                    'q_paras': current_q_paras,
                    'opts_paras': current_opts_paras,
                    'correct_idx': 0 
                })
                current_q_paras = []
                current_opts_paras = []
            elif current_q_paras and len(current_opts_paras) != 0 and len(current_opts_paras) != 5:
                current_q_paras = []
                current_opts_paras = []
                
            current_q_paras.append(para)

    # Sonuncu sual üçün yoxlama
    if current_q_paras and len(current_opts_paras) == 5:
        valid_questions.append({
            'q_paras': current_q_paras,
            'opts_paras': current_opts_paras,
            'correct_idx': 0
        })

    print(f"Ümumi tapılan uyğun (5 variantlı) sual sayı: {len(valid_questions)}")

    if len(valid_questions) < 25:
        print("Xəta: Sənəddə kifayət qədər (ən azı 25 ədəd) 5 variantlı sual tapılmadı!")
        return

    test_adlari = ['A', 'B', 'C', 'D', 'E']
    opt_letters = ['A', 'B', 'C', 'D', 'E']
    
    cavab_doc = Document()
    cavab_doc.add_heading('Cavab Açarları', 0)
    
    for hərf in test_adlari:
        random_questions = random.sample(valid_questions, 25)
        
        test_doc = Document()
        test_doc.add_heading(f'Sınaq İmtahanı - {hərf}', 0)
        
        cavab_doc.add_heading(f'{hərf} Açarı', 1)
        
        for q_idx, q_data in enumerate(random_questions, 1):
            
            # Sualın paraqraflarını kopyalayırıq
            for i, q_para in enumerate(q_data['q_paras']):
                if i == 0:
                    # Yalnız ilk abzasda təmizləmə edib 1-dən 25-ə nömrələyirik
                    kopyala_ve_deyis(q_para, test_doc, is_question=True, q_num=q_idx)
                else:
                    kopyala_ve_deyis(q_para, test_doc)
            
            # Variantları qarışdırırıq
            opt_indices = list(range(5))
            random.shuffle(opt_indices)
            
            correct_letter = ''
            for new_opt_idx, original_opt_idx in enumerate(opt_indices):
                yeni_herf = opt_letters[new_opt_idx] + ")"
                original_para = q_data['opts_paras'][original_opt_idx]
                
                # Yeni variant hərfini qoyuruq
                kopyala_ve_deyis(original_para, test_doc, is_option=True, new_letter=yeni_herf)
                
                if original_opt_idx == q_data['correct_idx']:
                    correct_letter = opt_letters[new_opt_idx]
            
            cavab_doc.add_paragraph(f"{q_idx}. {correct_letter}")
            test_doc.add_paragraph("") 
            
        test_doc.save(f'Test_{hərf}.docx')
        print(f"✅ Test_{hərf}.docx faylı yaradıldı və nömrələr tam təmizlənib 1-25 edildi.")
        
    cavab_doc.save('Cavab_Acari.docx')
    print("\n✅ Bütün düzgün cavablar 'Cavab_Acari.docx' faylına yazıldı.")

if __name__ == "__main__":
    hazirla_testleri()