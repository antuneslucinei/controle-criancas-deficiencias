package com.faculdadetrabalho;

public class Crianca {
    private String nome;
    private String dataNascimento;
    private String turno;
    private String turmaCodigo;
    private String anoEscolaridade;
    private String referenciaProf;
    private String possuiDeficiencia;
    private String descricaoDeficiencia;
    private String cidDeficiencia;
    private String entregouLaudo;
    private String monitora;
    private String atendimento;

    public Crianca(String nome, String dataNascimento,
            String turno, String turmaCodigo, String anoEscolaridade,
            String referenciaProf, String possuiDeficiencia,
            String descricaoDeficiencia,
            String cidDeficiencia, String entregouLaudo,
            String monitora, String atendimento) {
        this.nome = nome;
        this.dataNascimento = dataNascimento;
        this.turno = turno;
        this.turmaCodigo = turmaCodigo;
        this.anoEscolaridade = anoEscolaridade;
        this.referenciaProf = referenciaProf;
        this.possuiDeficiencia = possuiDeficiencia;
        this.descricaoDeficiencia = descricaoDeficiencia;
        this.cidDeficiencia = cidDeficiencia;
        this.entregouLaudo = entregouLaudo;
        this.monitora = monitora;
        this.atendimento = atendimento;
    }

    public String getNome() {
        return nome;
    }

    public String getDataNascimento() {
        return dataNascimento;
    }

    public String getTurno() {
        return turno;
    }

    public String getTurmaCodigo() {
        return turmaCodigo;
    }

    public String getAnoEscolaridade() {
        return anoEscolaridade;
    }

    public String getReferenciaProf() {
        return referenciaProf;
    }

    public String getPossuiDeficiencia() {
        return possuiDeficiencia;
    }

    public String getDescricaoDeficiencia() {
        return descricaoDeficiencia;
    }

    public String getCidDeficiencia() {
        return cidDeficiencia;
    }

    public String getEntregouLaudo() {
        return entregouLaudo;
    }

    public String getMonitora() {
        return monitora;
    }

    public String getAtendimento() {
        return atendimento;
    }

    public void setMonitora(String monitora) {
        this.monitora = monitora;
    }

    public void setAtendimento(String atendimento) {
        this.atendimento = atendimento;
    }
}
