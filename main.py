import sys
import calcular_invoice

def menu():
    while True:
        print("\n=== Menu de Aplicações - Empresa Tools ===")
        print("1. Calcular Invoice (Timesheet)")
        print("0. Sair")
        
        opcao = input("\nEscolha uma opção: ").strip()
        
        if opcao == '1':
            try:
                calcular_invoice.run()
            except Exception as e:
                print(f"\nErro ao executar Calcular Invoice: {e}")
        elif opcao == '0':
            print("Saindo...")
            sys.exit(0)
        else:
            print("Opção inválida. Tente novamente.")

if __name__ == "__main__":
    menu()
