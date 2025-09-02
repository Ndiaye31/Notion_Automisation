
# openai_manager.py
"""Fonctions pour utiliser OpenAI de façon simple"""
from openai import OpenAI
from config import OPENAI_API_KEY, OPENAI_MODEL


def creer_client_openai():
    """Crée un client OpenAI"""
    if not OPENAI_API_KEY:
        print("❌ Clé OpenAI manquante !")
        return None
    
    try:
        client = OpenAI(api_key=OPENAI_API_KEY)
        print("✅ Client OpenAI connecté")
        return client
    except Exception as e:
        print(f"❌ Erreur connexion OpenAI : {e}")
        return None


def generer_questions_reponses(client, texte, nb_questions=10):
    """Génère des questions-réponses à partir du texte"""
    if not client or not texte.strip():
        return ""
    
    # Limiter la taille du texte pour éviter les erreurs
    texte_limite = texte[:4000] if len(texte) > 4000 else texte
    
    prompt = f"""
    À partir du texte suivant, génère {nb_questions} questions à choix multiples avec leurs réponses.
    
    Format souhaité :
    Q1: [Ta question ici]
    A) [Option A]
    B) [Option B] 
    C) [Option C]
    D) [Option D]
    Réponse: [La bonne lettre]
    
    Q2: [Autre question]
    ...
    
    Texte à utiliser :
    {texte_limite}
    """
    
    try:
        response = client.chat.completions.create(
            model=OPENAI_MODEL,
            messages=[
                {
                    "role": "system", 
                    "content": "Tu es un prof qui crée des quiz. Fais des questions claires et utiles."
                },
                {"role": "user", "content": prompt}
            ],
            temperature=0.7,  # Un peu de créativité
            max_tokens=2000   # Limiter la réponse
        )
        
        resultat = response.choices[0].message.content
        print(f"✅ Questions générées ({len(resultat)} caractères)")
        return resultat
        
    except Exception as e:
        print(f"❌ Erreur génération questions : {e}")
        return ""
