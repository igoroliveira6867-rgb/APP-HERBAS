/* Herbas diárias — configuração do Firebase
   ------------------------------------------------------------------
   No console do Firebase: Configurações do projeto (engrenagem) › Geral ›
   Seus apps › seu app da Web › "Configuração e instalação do SDK" › Config.
   Copie o bloco "const firebaseConfig = { ... };" e cole no lugar do
   bloco abaixo. Copie só esse bloco, sem as linhas "import".
   (Esses dados não são senha: servem para o app achar o seu projeto.
   Quem protege os dados são as regras do Firestore.) */

const firebaseConfig = {
  apiKey: "COLE_AQUI",
  authDomain: "SEU-PROJETO.firebaseapp.com",
  projectId: "SEU-PROJETO",
  storageBucket: "SEU-PROJETO.firebasestorage.app",
  messagingSenderId: "000000000000",
  appId: "1:000000000000:web:0000000000000000"
};
