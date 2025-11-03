"""Script to learn Excel format from 202507 sample"""
import sys
from pathlib import Path
from src.config_loader import Config
from src.deepseek_api import DeepSeekAPI
from src.excel_knowledge_base import ExcelKnowledgeBase
from src.comprehensive_trainer import ComprehensiveTrainer

def main():
    """Learn Excel format from sample"""
    config = Config()
    
    if not config.get('use_deepseek') or not hasattr(config, 'deepseek_api_key') or not config.deepseek_api_key:
        print("Error: DeepSeek API key required for learning")
        sys.exit(1)
    
    # Initialize DeepSeek API
    deepseek_api = DeepSeekAPI(
        api_key=config.deepseek_api_key,
        model=config.get('deepseek_model', 'deepseek-chat'),
        api_url=config.get('deepseek_api_url', 'https://api.deepseek.com/v1/chat/completions')
    )
    
    # Multiple sample data paths (202507 and 202509)
    sample_pairs = [
        ("ECF_Chen Yichi_202507/ECF_Chen Yichi_202507", 
         "ECF_Chen Yichi_202507/ECF_Chen Yichi_202507/ECF_Chen Yichi_202507.xls"),
        ("ECF_Chen_Yichi_202509/ECF_Chen_Yichi_202509", 
         "ECF_Chen_Yichi_202509/ECF_Chen_Yichi_202509/ECF_Chen Yichi_202509.xls")
    ]
    
    # Check all samples exist
    for sample_dir, sample_excel in sample_pairs:
        if not Path(sample_dir).exists():
            print(f"Warning: Sample directory not found: {sample_dir}")
        if not Path(sample_excel).exists():
            print(f"Warning: Sample Excel not found: {sample_excel}")
    
    # Comprehensive training
    print("\n" + "=" * 60)
    print("STARTING COMPREHENSIVE TRAINING")
    print("=" * 60)
    
    trainer = ComprehensiveTrainer(deepseek_api)
    comprehensive_knowledge = trainer.train_comprehensive_mapping(sample_pairs)
    
    # Also run standard learning for compatibility
    knowledge_base = ExcelKnowledgeBase()
    structure_knowledge = knowledge_base.learn_from_multiple_samples(
        sample_pairs=sample_pairs,
        deepseek_api=deepseek_api
    )
    
    # Merge knowledge
    if 'excel_structure' in structure_knowledge:
        comprehensive_knowledge['excel_structure'] = structure_knowledge['excel_structure']
    
    # Save comprehensive knowledge
    knowledge_base.save_knowledge(comprehensive_knowledge)
    
    print("\n" + "=" * 60)
    print("COMPREHENSIVE TRAINING COMPLETE")
    print("=" * 60)
    print(f"Knowledge saved to: {knowledge_base.knowledge_file}")
    
    # Print summary
    print("\n=== TRAINING SUMMARY ===")
    if 'excel_mapping' in comprehensive_knowledge:
        em = comprehensive_knowledge['excel_mapping']
        print(f"Target sheet: {em.get('target_sheet')}")
        print(f"Header row: {em.get('header_row')}")
        print(f"Data start row: {em.get('data_start_row')}")
    
    if 'extraction_rules' in comprehensive_knowledge:
        er = comprehensive_knowledge['extraction_rules']
        print(f"\nRequired fields to extract: {len(er.get('required_fields', []))}")
        for field in er.get('required_fields', [])[:5]:
            print(f"  - {field.get('field_name', 'unknown')}")
    
    if 'auto_fill_rules' in comprehensive_knowledge:
        af = comprehensive_knowledge['auto_fill_rules']
        print(f"\nAuto-fill rules:")
        print(f"  Fixed values: {len(af.get('fixed_values', {}))}")
        print(f"  Calculated fields: {len(af.get('calculated_fields', {}))}")
        print(f"  Sequential fields: {len(af.get('sequential_fields', {}))}")
    
    if 'user_prompt_rules' in comprehensive_knowledge:
        up = comprehensive_knowledge['user_prompt_rules']
        print(f"\nUser prompts needed:")
        print(f"  Always ask: {len(up.get('always_ask', []))}")
        print(f"  Ask if missing: {len(up.get('ask_if_missing', []))}")

if __name__ == "__main__":
    main()

